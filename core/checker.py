"""Прогон правил качества и сбор Excel-отчёта.

Порядок: rules.json или material_rules.json, таблицы из SQLite в память,
фильтр области правила, валидатор, строка в сводке, лист Report.
Итог на Report: полнота с весом 0,4 и соответствие с весом 0,2.
Серые правила (GRAY_REPORT_RULES) в этот итог не входят.
Повтор одной пары «код правила + таблица» в сводку не пишется."""

import os
import json
import shutil
import pandas as pd
import logging
import traceback
import re
from datetime import datetime
from typing import Optional
import sys
import time
import threading
from concurrent.futures import ThreadPoolExecutor
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.formatting.rule import DataBarRule
from openpyxl.utils import get_column_letter, column_index_from_string
current_dir = os.path.dirname(os.path.abspath(__file__))
parent_dir = os.path.dirname(current_dir)
if parent_dir not in sys.path:
    sys.path.insert(0, parent_dir)
try:
    from utils.empty_rows import fully_empty_rows_mask
    from utils.sqlite_safe import connect_sqlite
    from utils.symbols import Symbols
    from utils.column_matcher import ColumnMatcher
    from utils.file_manager import ErrorFileManager
    from core.memory_manager import MemoryManager
    from utils.run_progress import RunProgress
    from validators.completeness import CompletenessValidator
    from validators.conformity import ConformityValidator
    from validators.cross_column import CrossColumnEqualityValidator
    from validators.cross_column_equality import CrossColumnEqualityCheckValidator
    from validators.payment_terms_consistency import PaymentTermsConsistencyValidator
    from validators.recon_account_consistency import ReconAccountConsistencyValidator
    from validators.text_validators import SpecialCharactersValidator, ConsecutiveSpacesValidator, UppercaseValidator
    from validators.advanced_special_characters import AdvancedSpecialCharactersValidator
    from validators.logical_validator import LogicalValidator
    from utils.equipment_matrix_rules import (
        COOLER_STATUS_CODES,
        cooler_scope_skip_reason,
        eval_rcconf_278_1,
        eval_rcconf_342_1,
        eval_rcconf_342_2,
        load_cooler_status_matrix,
        load_door_equivalent_matrix,
        load_door_equivalent_skips,
        norm_material_key,
        norm_block_code,
        norm_category_code,
        norm_cde_type,
        norm_equipment_status,
        account_group_like_7pct,
        to_decimal_doors,
    )
    from utils.dm_customer_equipment import (
        build_cuobj_to_matnr,
        build_estat_to_txt04,
        filter_jest_dm,
        filter_tj30t_dm,
        filter_vequi_dm,
        ltrim_zeros,
        norm_objnr,
    )
except ImportError as e:
    print(f'Ошибка импорта: {e}')
    raise

class FastDataQualityChecker:
    """Один прогон отчёта: загрузка таблиц, исполнение правил, сводка и лист Report."""
    CHECKER_BUILD_ID = '2026-09-18-rpconf-53-ausp-class'
    EQUIPMENT_COOLER_STATUS_MATRIX_RULES = frozenset({'RCCONF_342.1', 'RCCONF_342.2'})
    EQUIPMENT_DOOR_EQUIVALENT_MATRIX_RULES = frozenset({'RCCONF_278.1'})
    # Completeness only: field empty → fail; scope cooler+status (not format/matrix rules)
    EQUIPMENT_FIELD_COMPLETENESS_RULES = {
        'RCCOMP_386.1': ('INBDT', 'installation_date'),
        'RCCOMP_387.1': ('ANSDT', 'acquisition_date'),
        'RCCOMP_389.1': ('TYPBZ', 'equipment_model'),
        'RCCOMP_388.1': ('EQKTX', 'equipment_description'),
    }
    # Conformity Data Format: empty → skip ''; cooler+status scope; filled + invalid date → fail
    EQUIPMENT_FIELD_DATE_FORMAT_RULES = {
        'RCCONF_386.1': ('INBDT', 'installation_date'),
        'RCCONF_387.1': ('ANSDT', 'acquisition_date'),
    }
    # Conformity past-date: empty → skip ''; filled date < sysdate → ok
    # require_cooler_scope=True → same cooler+status as 386.1; False → only NULL check (387.2 TZ)
    EQUIPMENT_FIELD_DATE_PAST_RULES = {
        'RCCONF_386.2': {
            'col': 'INBDT',
            'logical': 'installation_date',
            'require_cooler_scope': True,
        },
        'RCCONF_387.2': {
            'col': 'ANSDT',
            'logical': 'acquisition_date',
            'require_cooler_scope': False,
        },
    }
    # Conformity Spelling: EQKTX special chars; empty → skip; cooler+status scope
    EQUIPMENT_SPELLING_SPECIAL_CHARS_RULES = {
        'RCCONF_388.2': ('EQKTX', 'equipment_description'),
        'RCCONF_389.2': ('TYPBZ', 'equipment_model'),
    }
    EQUIPMENT_EQKTX_VS_MAKT_RULES = frozenset({'RCCONF_388.3'})
    # Conformity: filled value must include letters or digits (TZ); empty → skip; cooler scope
    # Note: rule titles say "upper/capital" but technical_definition is alphanumeric content
    EQUIPMENT_ALPHANUMERIC_CONTENT_RULES = {
        'RCCONF_389.1': ('TYPBZ', 'equipment_model'),
        'RCCONF_388.1': ('EQKTX', 'equipment_description'),
    }
    # AUSP_EQUIPMENT char completeness; ATINN 52 → ATLFV (number_of_doors)
    EQUIPMENT_AUSP_CHAR_COMPLETENESS_RULES = {
        'RCCOMP_278.1': {
            'atinn': '24',
            'value_cols': ('ATWRT',),
            'pivot_col': 'ATINN_24',
            'logical': 'target_coolers_doors_code',
            'require_cooler_scope': False,
        },
        'RCCOMP_278.2': {
            'atinn': '52',
            'value_cols': ('ATLFV', 'ATFLV', 'ATWRT'),
            'pivot_col': 'ATINN_52',
            'logical': 'number_of_doors',
            'require_cooler_scope': True,
        },
        'RCCOMP_340.1': {
            'atinn': '30',
            'value_cols': ('ATWRT',),
            'pivot_col': 'ATINN_30',
            'logical': 'cde_category_code',
            'require_cooler_scope': True,
        },
        'RCCOMP_341.1': {
            'atinn': '27',
            'value_cols': ('ATWRT',),
            'pivot_col': 'ATINN_27',
            'logical': 'cs_branding',
            'require_cooler_scope': True,
        },
    }
    # dm_customer_general hard scope: no central order block S (AUFSD)
    DM_CUSTOMER_GENERAL_AUFSD_EXCLUDE = frozenset({'S'})
    ADRC_TABLE_ALIASES = frozenset({'ADRC', 'DM_CUSTOMER_ADDRESS', '/LOT/GC_ADR', 'LOTGC_ADR', 'LOT_GC_ADR'})
    LOT_GC_ADR_TABLE_ALIASES = frozenset({'/LOT/GC_ADR', 'LOTGC_ADR', 'LOT_GC_ADR'})
    # LOT_GC_ADR / ADRC / ADR2 / ADR6: клиент только через BUT020 (не CLIENT)
    KNA1_JOIN_VIA_BUT020_TABLES = frozenset({'ADRC', 'ADR2', 'ADR6', '/LOT/GC_ADR', 'LOTGC_ADR', 'LOT_GC_ADR'})
    # AUSP customer: PARTNER_GUID → BUT000 → PARTNER → KNA1 (не AUSP_EQUIPMENT)
    AUSP_KNA1_VIA_BUT000_TABLES = frozenset({'AUSP_143', 'AUSP_601', 'AUSP_148', 'AUSP_151', 'AUSP'})
    # Equipment: только maintenance plant SWERK LIKE 36% / 38% / 39%
    EQUIPMENT_SWERK_PREFIXES = ('36', '38', '39')
    EQUIPMENT_TABLES = frozenset({'V_EQUI', 'JEST', 'AUSP_EQUIPMENT'})
    # Гео-правила: LOT_GC_ADR.ADRNR → BUT020.Addr.No. → PARTNER → KNA1
    RULES_LOT_GC_ADR_BUT020 = frozenset({
        'RCCONF_383.1', 'RCCONF_383.2', 'RCCONF_383.3', 'RCCONF_383.4',
        'RCCONF_384.1', 'RCCONF_384.2', 'RCCONF_384.3',
        'RCCOMP_383.1', 'RCCOMP_384.1',
    })
    # Формат координат: любое число знаков после . или ,
    GEO_COORD_FORMAT_RULES = frozenset({'RCCONF_383.1', 'RCCONF_384.1'})
    GEO_COORD_FORMAT_RE = r'^-?\d{1,3}[.,]\d+$'
    RULES_KTOKD_ONLY_9038_SCOPE = frozenset({'RCCOMP_113.1', 'RCCOMP_115.1', 'RCCOMP_142.1', 'RCCOMP_143.1'})
    RULES_FORCE_KNA1_KTOKD_JOIN = frozenset({
        'RCCONF_113.1', 'RCCONF_115.11', 'RCCONF_24.1', 'RCCOMP_113.1', 'RCCOMP_115.1',
        'RCCOMP_142.1', 'RCCOMP_143.1', 'RCCONF_154.4', 'RCCOMP_149.1', 'RCCOMP_149.2',
        'RCCONF_383.1', 'RCCONF_383.2', 'RCCONF_383.3', 'RCCONF_383.4',
        'RCCONF_384.1', 'RCCONF_384.2', 'RCCONF_384.3',
        'RCCOMP_383.1', 'RCCOMP_384.1',
    })
    RULES_ERROR_EXPORT_KNA1_KTOKD = frozenset({
        'RCCOMP_113.1', 'RCCOMP_115.1', 'RCCONF_113.1', 'RCCONF_24.1', 'RCCONF_115.11',
        'RCCOMP_142.1', 'RCCOMP_143.1', 'RCCONF_154.4', 'RCCOMP_149.1', 'RCCOMP_149.2',
        'RCCONF_383.1', 'RCCONF_383.2', 'RCCONF_383.3', 'RCCONF_383.4',
        'RCCONF_384.1', 'RCCONF_384.2', 'RCCONF_384.3',
        'RCCOMP_383.1', 'RCCOMP_384.1',
    })
    RULES_SAVE_ALL_ERRORS = frozenset({
        'RCCONF_39.5', 'RCCONF_39.5.2', 'RCCONF_18.2', 'RCCONF_63.1',
        'RCCOMP_149.1', 'RCCOMP_149.2',
    })
    TABLES_SAVE_ALL_ERRORS = frozenset({'ADR2', 'BUT000', 'KNVP'})
    ADR2_NON_BLOCKED_MOBILE_RULES = frozenset({
        'RCCOMP_375.1.2',
        'RCCONF_39.3', 'RCCONF_39.3.2', 'RCCONF_39.5', 'RCCONF_39.5.2',
    })
    ADR2_RCCOMP_375_1_RULES = frozenset({'RCCOMP_375.1'})
    # Пустой PERSNUMBER: без центрального блока S и только клиенты с KNVV 01/01, без 04/02.
    ADR2_PHONE_EMPTY_PERS_RULES = frozenset({'RCCOMP_375.1', 'RCCONF_39.3', 'RCCONF_39.5'})
    ADR2_SEASONAL_MISSING_PHONE_RULES = frozenset({'RCCOMP_375.1'})
    ADR2_KNVV_EXPORT_ENRICH_RULES = frozenset({
        'RCCONF_39.3', 'RCCONF_39.3.2', 'RCCONF_39.5', 'RCCONF_39.5.2', 'RCCOMP_375.1.2',
    })
    KNA1_JOIN_BLOCKED_COLUMNS = frozenset({'CLIENT', 'CL', 'MANDT', 'MANDANT'})
    # Временно вне score: правило крутится, строка в Сводке серая. Не путать с RPCOMP_284.1.
    GRAY_REPORT_RULES = frozenset({'RPCONF_284.1'})
    GRAY_REPORT_NOTE = 'Временно не входит в итоговый score качества данных. Правило выполняется, строка серая.'

    def __init__(self, db_path: str, rules_file: str, output_dir: str='quality_reports', parallel_tables: int=0, use_async_load: bool=False, debug: bool=False, reference_datetime=None, save_all_errors: bool=False, use_parquet_cache: bool=True, rebuild_parquet_cache: bool=False, report_prefix: str='quality_check_report'):
        """Пути к базе, файлу правил и папке, куда ляжет Excel."""
        self.db_path = db_path
        self.rules_file = rules_file
        self.output_dir = output_dir
        self.report_prefix = str(report_prefix or 'quality_check_report').strip() or 'quality_check_report'
        self.parallel_tables = max(0, int(parallel_tables))
        self.use_async_load = bool(use_async_load)
        self.debug = bool(debug)
        self.reference_datetime = reference_datetime
        self.save_all_errors = bool(save_all_errors)
        self.use_parquet_cache = bool(use_parquet_cache)
        self.rebuild_parquet_cache = bool(rebuild_parquet_cache)
        # Профиль выбирает набор правил и каталог отчёта. База одна и та же.
        self.load_profile = 'material' if os.path.basename(str(rules_file)).lower() == 'material_rules.json' else 'customer'
        self._parallel_lock = threading.Lock() if self.parallel_tables else None
        self._results_lock = threading.Lock()
        self._equipment_lookup_lock = threading.RLock()
        self._thread_rule_state = threading.local()
        self.memory_manager = MemoryManager(
            db_path,
            use_parquet_cache=self.use_parquet_cache,
            rebuild_parquet_cache=self.rebuild_parquet_cache,
            load_profile=self.load_profile,
        )
        print(f'[CHECKER] {self.CHECKER_BUILD_ID} | {os.path.abspath(__file__)}', flush=True)
        self.error_manager = ErrorFileManager(output_dir)
        self.column_matcher = ColumnMatcher()
        self.symbols = Symbols()
        self.results = []
        self.rule_errors = {}
        self.saved_error_files = {}
        self.last_errors_dir = None
        self.last_report_path = None
        self.last_stable_report_path = None
        self.last_file_timestamp = None
        self.suspicious_rules = []
        self.processed_rules = 0
        self.skipped_rules = 0
        self.run_progress = None
        self._progress_lock = threading.Lock()
        self._progress_done_keys = set()
        self.logger = logging.getLogger('FastDQChecker')
        self.MAX_ERRORS_TO_SAVE = 100000
        self.EXCEL_MAX_ROWS = 1048576
        self.MASS_ERROR_THRESHOLD = 0.5
        self.column_map = self._load_column_map()
        self.ausp_atinn_mapping = self._load_ausp_atinn_mapping()
        self.colors = {'green': PatternFill(start_color='C6EFCE', end_color='C6EFCE', fill_type='solid'), 'red': PatternFill(start_color='FFC7CE', end_color='FFC7CE', fill_type='solid'), 'orange': PatternFill(start_color='FFEB9C', end_color='FFEB9C', fill_type='solid'), 'dark_red': PatternFill(start_color='FF9999', end_color='FF9999', fill_type='solid'), 'gray': PatternFill(start_color='8D8D8D', end_color='8D8D8D', fill_type='solid'), 'header': PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid'), 'header_font': Font(color='FFFFFF', bold=True), 'normal_font': Font(name='Calibri', size=11), 'bold_font': Font(bold=True), 'error_font': Font(color='FF0000', bold=True), 'success_font': Font(color='00B050', bold=True), 'gray_font': Font(name='Calibri', size=11, color='595959')}
        self.current_table = None
        self.current_rule = None
        self.start_time = None
        self.table_start_time = None
        # JOIN caches: avoid redoing BUT020/KNA1 merges on every rule of the same table
        self._but020_mapped_df = None
        self._but020_partner_lookup_cache = {}
        self._kna1_ktokd_lookup_df = None
        self._kna1_aufsd_lookup_df = None
        self._table_kna1_preenrich_done = set()
        os.makedirs(output_dir, exist_ok=True)
        os.makedirs(os.path.join(output_dir, 'errors'), exist_ok=True)
        logging.basicConfig(level=logging.INFO, format='%(levelname)s:%(name)s: %(message)s')
        self.table_handlers = self._load_table_handlers()

    def _saves_all_errors(self, rule_code, table_name):
        """Unlimited error export — only when explicitly enabled (--save-all-errors)."""
        if not getattr(self, 'save_all_errors', False):
            return False
        rule_u = self._normalize_rule_code(rule_code)
        tbl = str(table_name or '').strip().upper()
        if rule_u in self.RULES_SAVE_ALL_ERRORS:
            return True
        if tbl in self.TABLES_SAVE_ALL_ERRORS:
            return True
        if tbl.startswith('DFKKBPTAXNUM'):
            return True
        return False

    def _error_save_limit(self, rule_code, table_name):
        return None

    def _load_column_map(self):
        column_map_path = os.path.join(parent_dir, 'json files', 'column_map.json')
        try:
            if os.path.exists(column_map_path):
                with open(column_map_path, 'r', encoding='utf-8') as f:
                    column_map = json.load(f)
                print(f'[INFO] Загружен маппинг колонок для {len(column_map)} таблиц')
                return column_map
            else:
                print(f'[WARN] Файл column_map.json не найден: {column_map_path}')
                return {}
        except Exception as e:
            print(f'[WARN] Ошибка загрузки column_map.json: {e}')
            return {}

    def _load_ausp_atinn_mapping(self):
        conf_path = os.path.join(parent_dir, 'json files', 'conf_ausp_atinn_mapping.json')
        try:
            if os.path.exists(conf_path):
                with open(conf_path, 'r', encoding='utf-8') as f:
                    data = json.load(f)
                mapping = data.get('column_name_checked_to_atinn', data) if isinstance(data, dict) else {}
                self.ausp_atinn_to_temporary_name = data.get('atinn_to_temporary_column_name', {}) if isinstance(data, dict) else {}
                if mapping:
                    print(f'[INFO] Загружен маппинг AUSP ATINN для {len(mapping)} правил, временные имена колонок: {len(self.ausp_atinn_to_temporary_name)}')
                return mapping
            self.ausp_atinn_to_temporary_name = {}
            return {}
        except Exception as e:
            print(f'[WARN] Ошибка загрузки conf_ausp_atinn_mapping.json: {e}')
            self.ausp_atinn_to_temporary_name = {}
            return {}

    def _normalize_ausp_name(self, name):
        if not name:
            return ''
        s = (name or '').strip().upper().replace(' ', '_')
        if s.startswith('Z_'):
            return s[2:]
        if s.startswith('Z') and len(s) > 1 and (s[1] != '_'):
            return s[1:]
        return s

    def _find_ausp_columns(self, columns, table_name):
        cols = [c for c in columns if c is not None]
        atinn_col = None
        atwrt_col = None
        for c in cols:
            raw = str(c).strip().upper()
            cu = raw.replace(' ', '').replace('_', '')
            if cu == 'ATINN':
                atinn_col = c
            if cu == 'ATWRT':
                atwrt_col = c
        if not atinn_col:
            atinn_col = self._find_column_alternative(cols, 'ATINN', table_name)
        if not atwrt_col:
            atwrt_col = self._find_column_alternative(cols, 'ATWRT', table_name)
        if not atinn_col:
            for c in cols:
                if 'ATINN' in str(c).upper() or re.sub('[^A-Za-z0-9]', '', str(c).upper()) == 'ATINN':
                    atinn_col = c
                    break
        if not atwrt_col:
            for c in cols:
                if 'ATWRT' in str(c).upper() or re.sub('[^A-Za-z0-9]', '', str(c).upper()) == 'ATWRT':
                    atwrt_col = c
                    break
        if not atinn_col:
            for c in cols:
                if re.sub('[^A-Za-z0-9]', '', str(c).upper()) == 'ATINN':
                    atinn_col = c
                    break
        if not atwrt_col:
            for c in cols:
                if re.sub('[^A-Za-z0-9]', '', str(c).upper()) == 'ATWRT':
                    atwrt_col = c
                    break
        if (table_name or '').strip().upper() == 'AUSP' and len(cols) >= 3:
            if not atinn_col:
                atinn_col = cols[1]
            if not atwrt_col:
                atwrt_col = cols[2]
        if (table_name or '').strip().upper() == 'AUSP' and (not atinn_col or not atwrt_col):
            self._debug_ausp_columns(columns, table_name)
        return (atinn_col, atwrt_col)

    def _debug_ausp_columns(self, columns, table_name):
        cols = [c for c in columns if c is not None]
        lines = ['', '   [AUSP DEBUG] === почему не найдены колонки ATINN/ATWRT ===', f'   [AUSP DEBUG] Всего колонок: {len(cols)}']
        for i, c in enumerate(cols):
            raw = str(c).strip().upper()
            cu = raw.replace(' ', '').replace('_', '')
            clean = re.sub('[^A-Za-z0-9]', '', raw)
            repr_c = repr(c)[:80]
            lines.append(f'   [AUSP DEBUG]   {i}: repr={repr_c}')
            lines.append(f'   [AUSP DEBUG]       upper={raw!r}  replace(space,_)={cu!r}  clean(only letters)={clean!r}')
            lines.append(f"   [AUSP DEBUG]       ==ATINN? {cu == 'ATINN'}  ==ATWRT? {cu == 'ATWRT'}  'ATINN' in name? {'ATINN' in raw}  'ATWRT' in name? {'ATWRT' in raw}")
        lines.append('   [AUSP DEBUG] === конец отладки ===')
        print('\n'.join(lines))
    AUSP_ATINN_TO_COLUMN = {'143': 'CCAF', '601': 'RED_OUTLET', '148': 'ZGLOBAL_CUSTOMER', '151': 'ZTRADE_NAME'}

    def _ausp_atinn_to_column_name(self, atinn_value):
        if atinn_value is None:
            return None
        return self.AUSP_ATINN_TO_COLUMN.get(str(atinn_value).strip())

    def _normalize_atinn_for_filter(self, value):
        if value is None or (isinstance(value, float) and pd.isna(value)):
            return ''
        s = str(value).strip()
        try:
            return str(int(float(s)))
        except (ValueError, TypeError):
            return re.sub('\\.0+$', '', s) if s else ''

    def _ausp_atinn_mask(self, series, atinn_value):
        return self._ausp_atinn_mask_any(series, [atinn_value])

    def _ausp_atinn_mask_any(self, series, atinn_values):
        targets = {self._normalize_atinn_for_filter(v) for v in (atinn_values or [])}
        targets.discard('')
        if not targets:
            return pd.Series(False, index=series.index)
        normalized = series.map(self._normalize_atinn_for_filter)
        return normalized.isin(targets)

    def _is_material_ausp_rule(self, rule):
        if not rule or self.load_profile != 'material':
            return False
        from utils.material_rule_evaluator import AUSP_RULE_CODES
        rc = self._normalize_rule_code(rule.get('rule_code'))
        return rc in AUSP_RULE_CODES

    AUSP_CUSTOMER_ATINN = frozenset({'143', '601', '148', '151'})
    AUSP_EQUIPMENT_ATINN = frozenset({'24', '27', '30', '52'})
    AUSP_EQUIPMENT_TABLE = 'AUSP_EQUIPMENT'

    def _resolve_ausp_atinn_value(self, rule):
        column_to_check = (rule.get('column_name_checked') or '').strip()
        biz = (rule.get('business_attribute_name') or '').strip()
        atinn_value = None
        if column_to_check:
            # ATINN_52 / ATINN-27 / ATINN(24) / ATINN=30
            m_us = re.search(r'ATINN[_\s\-]*[=\(]?\s*(\d+)\s*\)?', column_to_check, re.IGNORECASE)
            if m_us:
                atinn_value = str(int(m_us.group(1)))
            else:
                cu = column_to_check.upper()
                if '143' in cu or 'ATINN(143)' in cu or 'ATINN=143' in cu or ('ATINN =143' in cu):
                    atinn_value = '143'
                elif '601' in cu or 'ATINN=601' in cu or 'ATINN = 601' in cu:
                    atinn_value = '601'
                elif '148' in cu or 'ATINN=148' in cu:
                    atinn_value = '148'
                elif '151' in cu or 'ATINN=151' in cu:
                    atinn_value = '151'
        if atinn_value:
            return atinn_value
        if biz:
            bu = biz.upper()
            if 'CCAF' in bu or 'CAF' in bu:
                return '143'
            if 'RED' in bu and 'OUTLET' in bu or bu == 'OUTLET':
                return '601'
            if 'GLOBAL' in bu and 'CUSTOMER' in bu:
                return '148'
            if 'TRADE' in bu and 'NAME' in bu or ('TRADING' in bu and 'GROUP' in bu):
                return '151'
        candidates = [column_to_check] if column_to_check else []
        if biz and biz not in candidates:
            candidates.append(biz)
        if self.ausp_atinn_mapping and candidates:
            for key, val in self.ausp_atinn_mapping.items():
                key_norm = self._normalize_ausp_name(key)
                key_upper = (key or '').strip().upper()
                for cand in candidates:
                    if not cand:
                        continue
                    cand_norm = self._normalize_ausp_name(cand)
                    cand_upper = cand.strip().upper()
                    if key_upper == cand_upper or key_norm == cand_norm:
                        atinn_value = str(val).strip()
                        break
                if atinn_value:
                    break
        if not atinn_value and column_to_check:
            atinn_match = re.search('ATINN\\s*[=\\(]\\s*(\\d+)', column_to_check, re.IGNORECASE)
            if atinn_match:
                atinn_value = atinn_match.group(1).strip()
        return atinn_value

    def _is_ausp_like_table(self, table_name) -> bool:
        from utils.material_rule_evaluator import is_material_bpp_ausp_table
        tu = str(table_name or '').strip().upper()
        return tu in ('AUSP', self.AUSP_EQUIPMENT_TABLE) or tu.startswith('AUSP_') or is_material_bpp_ausp_table(tu)

    def _list_material_ausp_table_names(self) -> list[str]:
        from utils.material_rule_evaluator import CUSTOMER_AUSP_SLICES, MATERIAL_BPP_AUSP_TABLE, is_material_bpp_ausp_table
        names = []
        seen = set()

        def add(name):
            raw = str(name or '').strip()
            u = raw.upper()
            if not u or u in seen or u in CUSTOMER_AUSP_SLICES:
                return
            if u != 'AUSP' and not u.startswith('AUSP_') and not is_material_bpp_ausp_table(u):
                return
            seen.add(u)
            names.append(MATERIAL_BPP_AUSP_TABLE if is_material_bpp_ausp_table(u) else u)

        add(MATERIAL_BPP_AUSP_TABLE)
        add('AUSP_MATERIAL')
        add('AUSP')
        add('AUSP_CLASS')
        add('AUSP_CLASSIFICATION')
        add(self.AUSP_EQUIPMENT_TABLE)
        cache = getattr(self.memory_manager, 'data_cache', {}) or {}
        for key in cache:
            add(key)
        getter = getattr(self.memory_manager, '_get_all_table_names', None)
        if callable(getter):
            try:
                for key in getter() or []:
                    add(key)
            except Exception:
                pass
        return names

    def _first_available_material_ausp_table(self, missing_name, available_tables) -> Optional[str]:
        skip = str(missing_name or '').strip().upper()
        for name in self._list_material_ausp_table_names():
            if name == skip:
                continue
            if hasattr(self.memory_manager, 'table_exists') and self.memory_manager.table_exists(name):
                df = self.memory_manager.get_table(name)
                if df is not None and not df.empty:
                    return name
            if name in (available_tables or []):
                return name
            if hasattr(self.memory_manager, 'ensure_table_loaded') and self.memory_manager.ensure_table_loaded(name):
                df = self.memory_manager.get_table(name)
                if df is not None and not df.empty:
                    return name
        return None

    def _build_ausp_split(self, df, table_name):
        tu = (table_name or '').strip().upper()
        if df is None or df.empty or tu not in ('AUSP', self.AUSP_EQUIPMENT_TABLE):
            return None
        atinn_col, atwrt_col = self._find_ausp_columns(df.columns, table_name)
        if not atinn_col or not atwrt_col:
            return None
        out = {}
        for atinn_val, temp_name in self.AUSP_ATINN_TO_COLUMN.items():
            mask = self._ausp_atinn_mask(df[atinn_col], atinn_val)
            slice_df = df.loc[mask].copy()
            slice_df = slice_df.rename(columns={atwrt_col: temp_name})
            out[atinn_val] = (slice_df, temp_name)
        return out

    def _apply_ausp_filter(self, df, column_to_check, table_name, rule=None):
        if df is None or df.empty:
            return (None, None, None)
        t = (table_name or '').strip().upper()
        from utils.material_rule_evaluator import is_material_bpp_ausp_table
        if t not in ('AUSP', self.AUSP_EQUIPMENT_TABLE) and not t.startswith('AUSP_') and not is_material_bpp_ausp_table(t):
            return (None, None, None)
        if self._is_material_ausp_rule(rule):
            atinn_col, atwrt_col = self._find_ausp_columns(df.columns, table_name)
            if not atinn_col or not atwrt_col:
                return (None, None, None)
            print(f"      [AUSP] material: ATINN берётся из CABN.ATNAM=CCHBC_BPP_CODE (не 24/27/30/52), колонка '{atwrt_col}', строк: {len(df):,}")
            return (df, atwrt_col, atwrt_col)
        atinn_value = self._resolve_ausp_atinn_value(rule) if rule else None
        if not atinn_value:
            candidates = [(column_to_check or '').strip()]
            if rule:
                biz = (rule.get('business_attribute_name') or '').strip()
                if biz and biz not in candidates:
                    candidates.append(biz)
            if self.ausp_atinn_mapping:
                for key, val in self.ausp_atinn_mapping.items():
                    key_norm = self._normalize_ausp_name(key)
                    key_upper = (key or '').strip().upper()
                    for cand in candidates:
                        if not cand:
                            continue
                        cand_norm = self._normalize_ausp_name(cand)
                        cand_upper = cand.strip().upper()
                        if key_upper == cand_upper or key_norm == cand_norm:
                            atinn_value = str(val).strip()
                            break
                    if atinn_value:
                        break
            if not atinn_value and column_to_check:
                atinn_match = re.search(r'ATINN[_\s\-]*[=\(]?\s*(\d+)', column_to_check or '', re.IGNORECASE)
                if atinn_match:
                    atinn_value = atinn_match.group(1).strip()
        if not atinn_value:
            return (None, None, None)
        atinn_norm = self._normalize_atinn_for_filter(atinn_value)
        if t == self.AUSP_EQUIPMENT_TABLE and atinn_norm not in self.AUSP_EQUIPMENT_ATINN:
            print(f'      [WARN] AUSP_EQUIPMENT: ATINN={atinn_norm} не из {{24,27,30,52}}')
        if t == 'AUSP' and atinn_norm in self.AUSP_EQUIPMENT_ATINN:
            print(f'      [WARN] AUSP (customer): ATINN={atinn_norm} относится к AUSP_EQUIPMENT')
        atinn_col, atwrt_col = self._find_ausp_columns(df.columns, table_name)
        if t == 'AUSP_601' and atinn_norm == '601' and not atwrt_col:
            atwrt_col = self._find_col_by_names(df, ('RED_OUTLET', 'ZRED_OUTLET'))
        if not atinn_col or not atwrt_col:
            return (None, None, None)
        value_col = atwrt_col
        # DM: number_of_doors = ATINN 52 ATLFV (not ATWRT)
        if atinn_norm == '52':
            atlfv = self._find_col_by_names(df, ('ATLFV', 'ATFLV'))
            if atlfv:
                value_col = atlfv
                print(f'      [AUSP] ATINN=52: value column = {value_col} (number_of_doors)')
        mask = self._ausp_atinn_mask(df[atinn_col], atinn_value)
        filtered = df.loc[mask].copy()
        temporary_name = self._ausp_atinn_to_column_name(atinn_value)
        if not temporary_name and rule:
            temporary_name = (rule.get('business_attribute_name') or '').strip()
        if not temporary_name:
            temporary_name = value_col
        return (filtered, value_col, temporary_name)

    def _print_progress_bar(self, iteration, total, prefix='', suffix='', length=50, fill='█', print_end='\r'):
        percent = '{0:.1f}'.format(100 * (iteration / float(total)))
        filled_length = int(length * iteration // total)
        bar = fill * filled_length + '░' * (length - filled_length)
        sys.stdout.write(f'\r{prefix} |{bar}| {percent}% {suffix}')
        sys.stdout.flush()
        if iteration == total:
            sys.stdout.write('\n')

    def _progress_title(self):
        if str(getattr(self, 'load_profile', '') or '').strip().lower() == 'material':
            return 'Material'
        return 'Customer'

    def _start_run_progress(self):
        self.run_progress = RunProgress(self._progress_title())
        self._progress_done_keys = set()
        self.memory_manager.progress_hook = self._on_load_progress
        self.run_progress.start('старт')

    def _on_load_progress(self, loaded, total, table_name):
        progress = getattr(self, 'run_progress', None)
        if progress is None:
            return
        progress.update(loaded, total, str(table_name or ''))

    def _progress_set_phase(self, phase, total=1, detail=''):
        progress = getattr(self, 'run_progress', None)
        if progress is None:
            return
        progress.set_phase(phase, total=total, detail=detail)

    def _progress_complete_phase(self, detail=''):
        progress = getattr(self, 'run_progress', None)
        if progress is None:
            return
        progress.complete_phase(detail)

    def _progress_rule_started(self, table_name, rule_code):
        progress = getattr(self, 'run_progress', None)
        if progress is None:
            return
        progress.note(f'сейчас {table_name} {rule_code}')

    def _progress_rule_finished(self, table_name, rule_code, rule_index=None):
        progress = getattr(self, 'run_progress', None)
        if progress is None:
            return
        key = f'{table_name}|{rule_index}|{rule_code}'
        with self._progress_lock:
            if key in self._progress_done_keys:
                return
            self._progress_done_keys.add(key)
            progress.advance(1, f'{table_name} {rule_code}')

    def _progress_finish_table_rules(self, table_name, table_rules):
        for idx, rule in enumerate(table_rules or [], 1):
            code = ''
            if isinstance(rule, dict):
                code = rule.get('rule_code', '')
            self._progress_rule_finished(table_name, code, idx)

    def _count_rules_for_progress(self, rules_config, specific_table=None, table_list=None, only_rule_codes=None):
        def _filter_rules(rules, codes):
            if not codes:
                return list(rules or [])
            return [r for r in (rules or []) if r.get('rule_code') in codes]

        total = 0
        if specific_table:
            if specific_table in rules_config:
                return len(_filter_rules(rules_config[specific_table], only_rule_codes))
            if specific_table == 'AUSP':
                for name in self.AUSP_TABLE_GROUP:
                    if name in rules_config:
                        total += len(_filter_rules(rules_config[name], only_rule_codes))
                return total
            if specific_table == 'DFKKBPTAXNUM':
                for alias in self.DFKKBPTAXNUM_ALIASES:
                    if alias in rules_config:
                        total += len(_filter_rules(rules_config[alias], only_rule_codes))
                return total
            return 0
        if table_list:
            folded = {str(k).strip().casefold(): k for k in rules_config}
            for name in table_list:
                key = name if name in rules_config else folded.get(str(name).strip().casefold())
                if name == 'AUSP' or key == 'AUSP':
                    direct = _filter_rules(rules_config.get('AUSP', []), only_rule_codes)
                    if direct:
                        total += len(direct)
                    else:
                        for alias in self.AUSP_TABLE_GROUP:
                            if alias in rules_config:
                                total += len(_filter_rules(rules_config[alias], only_rule_codes))
                elif key:
                    total += len(_filter_rules(rules_config[key], only_rule_codes))
            return total
        for _table_name, table_rules in rules_config.items():
            total += len(_filter_rules(table_rules, only_rule_codes))
        return total

    def _finish_run_progress(self):
        progress = getattr(self, 'run_progress', None)
        if progress is None:
            return
        progress.finish('отчёт готов')
        self.memory_manager.progress_hook = None

    def _print_rule_stats(self, rule_code, total_rows, error_count, exec_time, is_suspicious=False, mass_error=False, not_evaluated=False):
        total_records = total_rows - error_count + error_count
        if total_records > 0:
            success_rate = (total_rows - error_count) / total_records * 100
            error_percent = error_count / total_records * 100
        else:
            success_rate = 0
            error_percent = 0
        if not_evaluated or (total_rows == 0 and error_count == 0):
            color = '\x1b[91m'
            status = '[!] НЕ ОЦЕНЕНО'
        elif error_count == 0:
            color = '\x1b[92m'
            status = '[OK] УСПЕШНО'
        elif mass_error:
            color = '\x1b[91m'
            status = '[!] МАССОВЫЕ'
        elif is_suspicious:
            color = '\x1b[93m'
            status = '[!] ПОДОЗР.'
        else:
            color = '\x1b[91m'
            status = '[!] ОШИБКИ'
        # Не показывать «100.0%» при ненулевых ошибках (округление 7/2.3M → 100.0)
        if error_count > 0 and success_rate >= 99.95:
            rate_s = f'{success_rate:7.4f}%'
            err_s = f'{error_percent:6.4f}%'
        else:
            rate_s = f'{success_rate:6.1f}%'
            err_s = f'{error_percent:5.1f}%'
        print(f'\r    {color}{status}\x1b[0m {rule_code:20} | Оценено: {total_rows:8,} | Успех: {rate_s} | Ошибок: {error_count:8,} ({err_s}) | Время: {exec_time:6.2f}с')

    def _print_table_header(self, table_name, rule_count, row_count):
        print('\n' + '=' * 100)
        print(f'ТАБЛИЦА: \x1b[1m{table_name}\x1b[0m')
        print(f"  Правил: {rule_count:3d} | Строк: {row_count:,} | Начало: {datetime.now().strftime('%H:%M:%S')}")
        print('-' * 100)

    def _print_table_summary(self, table_name, elapsed_time, success_count, error_count, suspicious_count):
        total_rules = success_count + error_count + suspicious_count
        success_percent = success_count / total_rules * 100 if total_rules > 0 else 0
        print('-' * 100)
        print(f'ИТОГ ТАБЛИЦЫ \x1b[1m{table_name}\x1b[0m:')
        print(f'  Всего правил: {total_rules:3d} | Время: {elapsed_time:.2f}с')
        print(f'  [OK] Успешно:    {success_count:3d} ({success_percent:.1f}%)')
        print(f'  [!] Ошибки:     {error_count:3d}')
        print(f'  [!] Подозрительные: {suspicious_count:3d}')
        print('=' * 100 + '\n')

    def _load_table_handlers(self, silent=False):
        handlers = {}
        import importlib

        def _log(msg):
            if not silent:
                print(msg)
        try:
            module = importlib.import_module('table_scripts.but000_handler')
            if hasattr(module, 'BUT000Handler'):
                handlers['BUT000'] = module.BUT000Handler
                _log(f'   [INFO] Загружен обработчик BUT000')
        except ImportError as e:
            _log(f'   [WARN] Не удалось загрузить обработчик BUT000: {e}')
        try:
            module = importlib.import_module('table_scripts.adrc_handler')
            if hasattr(module, 'ADRCHandler'):
                handlers['ADRC'] = module.ADRCHandler
                _log(f'   [INFO] Загружен обработчик ADRC')
        except ImportError as e:
            _log(f'   [WARN] Не удалось загрузить обработчик ADRC: {e}')
        try:
            module = importlib.import_module('table_scripts.kna1_handler')
            if hasattr(module, 'KNA1Handler'):
                handlers['KNA1'] = module.KNA1Handler
                _log(f'   [INFO] Загружен обработчик KNA1')
        except ImportError as e:
            _log(f'   [WARN] Не удалось загрузить обработчик KNA1: {e}')
        try:
            module = importlib.import_module('table_scripts.taxnum_handler')
            if hasattr(module, 'TaxNumHandler'):
                handlers['DFKKBPTAXNUM'] = module.TaxNumHandler
                handlers['DFKKBPTAXNUM1'] = module.TaxNumHandler
                handlers['DFKKBPTAXNUM2'] = module.TaxNumHandler
                handlers['DFKKBPTAXNUM3'] = module.TaxNumHandler
                handlers['DFKKBPTAXNUM4'] = module.TaxNumHandler
                handlers['DFKKBPTAXNUM5'] = module.TaxNumHandler
                handlers['DFKKBPTAXNUM6'] = module.TaxNumHandler
                _log(f'   [INFO] Загружен обработчик TaxNumHandler')
        except ImportError as e:
            _log(f'   [WARN] Не удалось загрузить обработчик TaxNumHandler: {e}')
        _log(f'   [INFO] Всего загружено обработчиков: {len(handlers)}')
        return handlers

    def reload_table_handlers(self):
        import importlib
        import sys
        mod_names = ('table_scripts.but000_handler', 'table_scripts.adrc_handler', 'table_scripts.kna1_handler', 'table_scripts.taxnum_handler')
        for name in mod_names:
            if name in sys.modules:
                try:
                    importlib.reload(sys.modules[name])
                except Exception as e:
                    print(f'   [WARN] reload {name}: {e}')
        self.table_handlers = self._load_table_handlers(silent=True)
        print(f'   [INFO] Обработчики таблиц обновлены с диска ({len(self.table_handlers)} шт.)')

    def _apply_rule_time_column_map(self, df, table_name: str):
        try:
            from utils.sap_fixed_headers import apply_fixed_sap_header
            df = apply_fixed_sap_header(df, table_name)
        except ImportError:
            pass
        try:
            from utils.column_map_resolver import apply_column_headers_for_rules
            return apply_column_headers_for_rules(df, table_name, self.column_map, parent_dir, log_renames=True)
        except ImportError:
            return df.copy() if df is not None else df

    def _get_table_for_rules(self, table_name: str):
        if not hasattr(self, '_rule_time_column_cache'):
            self._rule_time_column_cache = {}
        cache_key = str(table_name or '').strip().upper()
        if cache_key in self._rule_time_column_cache:
            return self._rule_time_column_cache[cache_key].copy()
        raw = self.memory_manager.get_table(table_name)
        if raw is None or raw.empty:
            return raw
        mapped = self._apply_rule_time_column_map(raw, table_name)
        self._rule_time_column_cache[cache_key] = mapped.copy()
        return self._rule_time_column_cache[cache_key].copy()

    def _get_mapped_column_name(self, table_name, column_name):
        try:
            from utils.column_map_resolver import map_logical_to_sap
            mapped = map_logical_to_sap(table_name, column_name, self.column_map, parent_dir)
            if mapped and mapped != column_name:
                print(f"      [MAP] {table_name}: '{column_name}' -> '{mapped}' (из column_map.json)")
            return mapped
        except ImportError:
            pass
        if not self.column_map:
            return column_name
        table_mapping = None
        if table_name in self.column_map:
            table_mapping = self.column_map[table_name]
        else:
            tn = str(table_name or '').strip().upper()
            for k, v in self.column_map.items():
                if str(k).strip().upper() == tn and isinstance(v, dict):
                    table_mapping = v
                    break
        if not table_mapping:
            return column_name
        for logical_name, real_name in table_mapping.items():
            if str(logical_name).startswith('_'):
                continue
            if str(real_name).upper() == str(column_name or '').upper():
                return column_name
        if column_name in table_mapping:
            return table_mapping[column_name]
        for logical_name, real_name in table_mapping.items():
            if str(logical_name).startswith('_'):
                continue
            if str(logical_name).upper() == str(column_name or '').upper():
                return real_name
        return column_name

    def _resolve_column_for_rule(self, df, column_name, table_name):
        if not column_name or df is None:
            return None
        try:
            from utils.column_map_resolver import resolve_column_in_df, map_logical_to_sap
            sap_name = map_logical_to_sap(table_name, column_name, self.column_map, parent_dir)
            for target in (sap_name, column_name):
                if not target:
                    continue
                found = resolve_column_in_df(df, target, table_name, self.column_map, parent_dir)
                if found:
                    if target != column_name or found != column_name:
                        print(f"      [MAP] Колонка по column_map: '{column_name}' -> '{found}'")
                    return found
        except ImportError:
            pass
        return self._find_column_alternative(df.columns, column_name, table_name)

    def _fix_column_name_for_taxnum(self, column_name, table_name):
        if table_name.startswith('DFKKBPTAXNUM') and len(table_name) > 12 and table_name[12:].isdigit():
            if column_name.upper().startswith('TAXNUM') and len(column_name) > 6 and column_name[6:].isdigit():
                return 'TAXNUM'
        if table_name == 'DFKKBPTAXNUM' and column_name.upper().startswith('TAXNUM'):
            return 'TAXNUM'
        return column_name

    def load_configuration(self):
        """Читает файл правил и оставляет только таблицы со списком проверок."""
        try:
            with open(self.rules_file, 'r', encoding='utf-8') as f:
                rules = json.load(f)
            if not isinstance(rules, dict):
                self.logger.error('[ERROR] rules file: ожидался JSON object')
                return {}
            # skip meta / non-table keys (_meta, comments)
            cleaned = {}
            for table, rows in rules.items():
                key = str(table or '').strip()
                if not key or key.startswith('_'):
                    continue
                if not isinstance(rows, list):
                    continue
                cleaned[key] = rows
            total_tables = len(cleaned)
            total_rules = sum(len(cleaned[table]) for table in cleaned)
            self._rules_cache = cleaned
            print(f'\n\x1b[1m[INFO]\x1b[0m Загружено {total_tables} таблиц, {total_rules} правил  ({os.path.basename(self.rules_file)} → {self.output_dir})')
            return cleaned
        except Exception as e:
            self.logger.error(f'Ошибка загрузки конфигурации: {e}')
            return {}

    def run_quality_checks_fast(self, specific_table: str=None, table_list: list=None, only_rule_codes: set | None=None, *, report_owners: set[str] | None=None):
        """Главный вход прогона: загрузка таблиц и проверка правил."""

        def _filter_rules(rules, codes):
            if not codes:
                return rules
            return [r for r in rules if r.get('rule_code') in codes]
        print(f'\n' + '=' * 100)
        print(f'\x1b[1mЗАПУСК ПРОВЕРОК КАЧЕСТВА ДАННЫХ\x1b[0m')
        print(f'Сборка checker: {self.CHECKER_BUILD_ID}')
        print(f'=' * 100)
        self.start_time = time.time()
        self._start_run_progress()
        self._rule_time_column_cache = {}
        self._but020_mapped_df = None
        self._but020_partner_lookup_cache = {}
        self._kna1_aufsd_lookup_df = None
        self._table_kna1_preenrich_done = set()
        self._material_rule_table_cache = {}
        self._marc_matnr_keys = None
        self._vequi_swerk_lookup = None
        self._but000_mapped_df = None
        self._but000_partner_guid_lookup = None
        rules_config = self.load_configuration()
        if not rules_config:
            self.logger.error('[ERROR] Не удалось загрузить конфигурацию правил')
            self._save_totals_by_table()
            self._finish_run_progress()
            return pd.DataFrame()
        planned_rules = self._count_rules_for_progress(
            rules_config,
            specific_table=specific_table,
            table_list=table_list,
            only_rule_codes=only_rule_codes,
        )
        self._progress_set_phase('load', total=1, detail='таблицы из базы')
        timestamp = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
        self.results = []
        self.rule_errors = {}
        self.suspicious_rules = []
        self.processed_rules = 0
        self.skipped_rules = 0
        if table_list:
            print(f'[INFO] Проверяем выбранные таблицы: {len(table_list)} шт.')
        elif specific_table:
            print(f'[INFO] Проверяем только таблицу: {specific_table}')
        else:
            print(f'[INFO] Проверяем все таблицы')
        if only_rule_codes:
            print(f'[INFO] Изолированный режим: только правила {sorted(only_rule_codes)}')
        print(f'[INFO] Настройки: все ошибки пишутся в Excel (лист до {self.EXCEL_MAX_ROWS - 1:,} строк, дальше следующий лист)')
        print(f'[INFO] parallel_tables={self.parallel_tables}, async_load={self.use_async_load}')
        print(f'\n[INFO] Загружаем данные из базы...')
        load_start = time.time()
        if hasattr(self.memory_manager, 'load_all_data_to_ram'):
            if specific_table:
                tables_to_load = self._expand_ausp_for_load([specific_table])
                print(f'[INFO] К загрузке (таблица и зависимости правил): {tables_to_load}')
                if self.use_async_load and hasattr(self.memory_manager, 'load_selected_tables_to_ram_async_sync'):
                    self.memory_manager.load_selected_tables_to_ram_async_sync(tables_to_load)
                elif hasattr(self.memory_manager, 'load_selected_tables_to_ram'):
                    self.memory_manager.load_selected_tables_to_ram(tables_to_load)
                else:
                    self.memory_manager.load_all_data_to_ram()
            elif table_list:
                tables_to_load = self._expand_ausp_for_load(list(table_list))
                print(f'[INFO] К загрузке (таблицы и зависимости правил): {tables_to_load}')
                if self.use_async_load and hasattr(self.memory_manager, 'load_selected_tables_to_ram_async_sync'):
                    self.memory_manager.load_selected_tables_to_ram_async_sync(tables_to_load)
                elif hasattr(self.memory_manager, 'load_selected_tables_to_ram'):
                    self.memory_manager.load_selected_tables_to_ram(tables_to_load)
                else:
                    self.memory_manager.load_all_data_to_ram()
            elif self.load_profile == 'material':
                tables_to_load = self._expand_ausp_for_load(list(rules_config.keys()))
                if self.use_async_load and hasattr(self.memory_manager, 'load_selected_tables_to_ram_async_sync'):
                    self.memory_manager.load_selected_tables_to_ram_async_sync(tables_to_load)
                elif hasattr(self.memory_manager, 'load_selected_tables_to_ram'):
                    self.memory_manager.load_selected_tables_to_ram(tables_to_load)
                else:
                    self.memory_manager.load_all_data_to_ram()
            elif self.use_async_load and hasattr(self.memory_manager, 'load_selected_tables_to_ram_async_sync'):
                all_tables = self.memory_manager._get_all_table_names()
                self.memory_manager.load_selected_tables_to_ram_async_sync(all_tables, add_reference_tables=True)
            else:
                self.memory_manager.load_all_data_to_ram()
        if hasattr(self.memory_manager, '_finalize_load_postprocess'):
            self.memory_manager._finalize_load_postprocess()
        available_tables = []
        if hasattr(self.memory_manager, 'data_cache'):
            available_tables = list(self.memory_manager.data_cache.keys())
        load_time = time.time() - load_start
        print(f'   [INFO] Загрузка завершена за {load_time:.2f} сек')
        self._progress_complete_phase('загрузка завершена')
        self._progress_set_phase('check', total=max(1, planned_rules), detail='правила')
        print(f'   [INFO] Доступно таблиц в памяти: {len(available_tables)}')
        if available_tables:
            table_sizes = []
            for table in available_tables[:10]:
                df = self.memory_manager.get_table(table)
                if df is not None:
                    table_sizes.append((table, len(df)))
            if table_sizes:
                print(f'\n   [INFO] Размеры таблиц (первые {len(table_sizes)}):')
                for table, size in sorted(table_sizes, key=lambda x: x[1], reverse=True)[:5]:
                    print(f'      {table:25} -> {size:10,} строк')
            if 'DFKKBPTAXNUM' in self.memory_manager.data_cache:
                print(f'\n   [INFO] Подсчёт строк по таблицам-алиасам DFKKBPTAXNUM (по каждой в отдельности):')
                aliases_to_show = getattr(self.memory_manager, 'DFKKBPTAXNUM_TABLES', ())
                for alias in aliases_to_show:
                    if alias in self.memory_manager.data_cache:
                        alias_df = self.memory_manager.get_table(alias)
                        n = len(alias_df) if alias_df is not None else 0
                        print(f'      {alias:25} -> {n:10,} строк')
        if self.parallel_tables:
            print(f'   [INFO] Параллельная обработка таблиц: {self.parallel_tables} потоков')
        print(f'\n\x1b[1m[INFO]\x1b[0m Обрабатываем правила:')
        if specific_table:
            if specific_table in rules_config:
                table_rules = _filter_rules(rules_config[specific_table], only_rule_codes)
                if not table_rules:
                    print(f"\n[WARN] Для таблицы '{specific_table}' нет правил с кодами {only_rule_codes}. Завершение.")
                    self._save_totals_by_table()
                    self._finish_run_progress()
                    return pd.DataFrame()
                self._process_table_rules(specific_table, table_rules, available_tables, timestamp)
            elif specific_table == 'AUSP':
                for t in self.AUSP_TABLE_GROUP:
                    if t in rules_config and t in available_tables:
                        table_rules = _filter_rules(rules_config[t], only_rule_codes)
                        if table_rules:
                            self._process_table_rules(t, table_rules, available_tables, timestamp)
            elif specific_table == 'DFKKBPTAXNUM':
                for alias in self.DFKKBPTAXNUM_ALIASES:
                    if alias in rules_config and alias in available_tables:
                        table_rules = _filter_rules(rules_config[alias], only_rule_codes)
                        if table_rules:
                            self._process_table_rules(alias, table_rules, available_tables, timestamp)
            else:
                print(f"\n[ERROR] В конфигурации нет правил для таблицы '{specific_table}'")
                print(f'   Доступные таблицы: {list(rules_config.keys())}')
                self._save_totals_by_table()
                self._finish_run_progress()
                return pd.DataFrame()
        elif table_list:
            folded_rules = {str(k).strip().casefold(): k for k in rules_config}

            def _rules_key(name):
                if name in rules_config:
                    return name
                return folded_rules.get(str(name).strip().casefold())

            tables_to_process = []
            for t in table_list:
                key = _rules_key(t)
                if t == 'AUSP' or key == 'AUSP':
                    direct = _filter_rules(rules_config.get('AUSP', []), only_rule_codes)
                    if direct:
                        tables_to_process.append(('AUSP', direct))
                    else:
                        for a in self.AUSP_TABLE_GROUP:
                            if a in rules_config:
                                tr = _filter_rules(rules_config[a], only_rule_codes)
                                if tr:
                                    tables_to_process.append((a, tr))
                elif key:
                    tr = _filter_rules(rules_config[key], only_rule_codes)
                    if tr:
                        tables_to_process.append((key, tr))
            missing = [t for t in table_list if _rules_key(t) is None and t != 'AUSP']
            if missing:
                print(f'\n[WARN] Таблицы не найдены в конфигурации: {missing}')
            total_tables = len(tables_to_process)
            print(f'   [INFO] Таблиц для проверки: {total_tables}')
            self._run_tables_loop(tables_to_process, available_tables, timestamp, total_tables)
        else:
            tables_to_process = []
            for table_name, table_rules in rules_config.items():
                tr = _filter_rules(table_rules, only_rule_codes)
                if tr:
                    tables_to_process.append((table_name, tr))
            total_tables = len(tables_to_process)
            print(f'   [INFO] Всего таблиц для проверки: {total_tables}')
            self._run_tables_loop(tables_to_process, available_tables, timestamp, total_tables)
        overall_time = time.time() - self.start_time
        file_timestamp = datetime.now().strftime('%Y-%m-%d_%H-%M-%S')
        self._progress_complete_phase('проверка завершена')
        self._print_final_statistics()
        save_total = max(1, len(self.rule_errors or {}))
        self._progress_set_phase('save', total=save_total, detail='файлы ошибок')
        self._save_rule_errors(file_timestamp)
        self._progress_complete_phase('ошибки сохранены')
        self._sync_results_error_files()
        try:
            self._save_totals_by_table(file_timestamp)
        except Exception as e:
            print(f'\n[ERROR] Ошибка записи в папку total: {e}')
            traceback.print_exc()
        report_name = self.report_prefix
        if specific_table:
            report_name = f'{self.report_prefix}_{self._safe_filename_token(specific_table)}'
        self._progress_set_phase('report', total=4, detail='сводка Excel')
        self._create_correct_report(report_name, file_timestamp, report_owners=report_owners)
        self._finish_run_progress()
        print(f'\n' + '=' * 100)
        print(f'\x1b[1mПРОВЕРКА ЗАВЕРШЕНА\x1b[0m')
        print(f'   Общее время: {overall_time:.2f} сек')
        print(f'   Скорость: {self.processed_rules / overall_time:.1f} правил/сек' if overall_time > 0 else '')
        print(f'=' * 100)
        results_df = pd.DataFrame(self.results)
        return results_df

    def _run_tables_loop(self, tables_to_process, available_tables, timestamp, total_tables):

        def do_one(item):
            i, (table_name, table_rules) = item
            try:
                self._thread_rule_state.save_result = True
                if self._parallel_lock:
                    with self._parallel_lock:
                        print(f'\n[ПРОГРЕСС] Таблица {i}/{total_tables}: {table_name}')
                else:
                    print(f'\n[ПРОГРЕСС] Таблица {i}/{total_tables}: {table_name}')
                self._process_table_rules(table_name, table_rules, available_tables, timestamp)
            except Exception as e:
                if self._parallel_lock:
                    with self._parallel_lock:
                        print(f'   \x1b[91m[ERROR]\x1b[0m Ошибка при обработке таблицы {table_name}: {str(e)}')
                else:
                    print(f'   \x1b[91m[ERROR]\x1b[0m Ошибка при обработке таблицы {table_name}: {str(e)}')
                traceback.print_exc()
                self._progress_finish_table_rules(table_name, table_rules)

        eq_tables = []
        other_tables = []
        for pair in tables_to_process:
            name = str(pair[0] or '').strip().upper()
            if name in self.EQUIPMENT_TABLES:
                eq_tables.append(pair)
            else:
                other_tables.append(pair)
        if eq_tables:
            print(f'   [INFO] Equipment cluster sequential ({len(eq_tables)}): {[p[0] for p in eq_tables]}')
            self._warmup_equipment_lookups()
            for i, pair in enumerate(eq_tables, 1):
                do_one((i, pair))
        rest_start = len(eq_tables) + 1
        if self.parallel_tables and len(other_tables) > 1:
            enumerated = list(enumerate(other_tables, rest_start))
            with ThreadPoolExecutor(max_workers=self.parallel_tables) as executor:
                list(executor.map(do_one, enumerated))
        else:
            for i, pair in enumerate(other_tables, rest_start):
                do_one((i, pair))

    def _process_table_rules(self, table_name, table_rules, available_tables, timestamp):
        """Одна таблица: есть ли она в памяти, сняты пустые строки, затем каждое её правило."""
        if table_name == 'AUSP' and table_rules and not any(
            str(r.get('table_name_checked') or r.get('table_name') or '').strip().upper() == 'AUSP'
            for r in table_rules
        ):
            by_table = {}
            for r in table_rules:
                t = r.get('table_name_checked') or r.get('table_name') or ''
                if t not in by_table:
                    by_table[t] = []
                by_table[t].append(r)
            for t in self.AUSP_TABLE_GROUP:
                if t in by_table and by_table[t]:
                    self._process_table_rules(t, by_table[t], available_tables, timestamp)
            return
        self.current_table = table_name
        self.table_start_time = time.time()
        if str(table_name or '').strip().upper() in self.EQUIPMENT_TABLES:
            self._warmup_equipment_lookups()
        if str(table_name or '').strip().upper() == 'KNB1':
            setattr(self, '_kna1_ktokd_lookup_df', None)
            setattr(self, '_kna1_aufsd_lookup_df', None)

        def _table_available(tname, avail):
            if hasattr(self.memory_manager, 'table_exists') and self.memory_manager.table_exists(tname):
                return True
            if tname in avail:
                return True
            if str(tname or '').strip().upper() == 'ADRC':
                return any((str(t).strip().upper() == 'ADRC' for t in avail))
            # есть в SQLite, но ещё не в RAM — догрузить (типичный кейс AUSP_EQUIPMENT)
            if hasattr(self.memory_manager, 'ensure_table_loaded') and self.memory_manager.ensure_table_loaded(tname):
                return True
            return False
        if not _table_available(table_name, available_tables):
            in_sqlite = False
            try:
                in_sqlite = bool(hasattr(self.memory_manager, 'db_has_table') and self.memory_manager.db_has_table(table_name))
            except Exception:
                in_sqlite = False
            if in_sqlite:
                print(f"   \x1b[91m[ERROR]\x1b[0m Таблица '{table_name}' есть в SQLite, но не загружена в RAM")
                skip_msg = 'Таблица есть в БД, но не загружена в память'
            else:
                print(f"   \x1b[91m[ERROR]\x1b[0m Таблица '{table_name}' НЕ НАЙДЕНА в SQLite и не в RAM")
                skip_msg = 'Таблица не найдена в БД'
            suffix = '...' if len(available_tables) > 10 else ''
            print(f'   [DEBUG] Таблицы в RAM: {sorted(available_tables)[:10]}{suffix}')
            print(f'   [DEBUG] Всего в RAM: {len(available_tables)}')
            similar_tables = [t for t in available_tables if table_name.replace('/', '_') in t or t.replace('/', '_') == table_name.replace('/', '_')]
            if similar_tables:
                print(f'   [DEBUG] Найдены похожие таблицы: {similar_tables}')
            if self._parallel_lock:
                with self._parallel_lock:
                    for _ in table_rules:
                        self.skipped_rules += 1
                    for rule in table_rules:
                        self._log_skipped_rule(rule, table_name, skip_msg, timestamp)
            else:
                for rule in table_rules:
                    self.skipped_rules += 1
                    self._log_skipped_rule(rule, table_name, skip_msg, timestamp)
            self._progress_finish_table_rules(table_name, table_rules)
            return
        df_raw = self.memory_manager.get_table(table_name)
        if (df_raw is None or df_raw.empty) and str(table_name or '').strip().upper() == self.AUSP_EQUIPMENT_TABLE:
            # ещё раз: пустая физическая → fallback из AUSP
            if hasattr(self.memory_manager, '_ensure_ausp_equipment_table'):
                self.memory_manager._ensure_ausp_equipment_table()
                df_raw = self.memory_manager.get_table(table_name)
        if df_raw is None or df_raw.empty:
            skip_reason = 'Таблица пуста'
            tn_u = str(table_name or '').strip().upper()
            if table_name in self.AUSP_TABLE_GROUP:
                atinn_val = table_name.replace('AUSP_', '')
                skip_reason = f'Таблица пуста (нет строк с ATINN={atinn_val} в AUSP)'
            elif tn_u == self.AUSP_EQUIPMENT_TABLE:
                skip_reason = self._ausp_equipment_empty_skip_reason()
            print(f'   \x1b[93m[WARN]\x1b[0m Таблица {table_name} пуста! Пропускаем...')
            if self._parallel_lock:
                with self._parallel_lock:
                    for rule in table_rules:
                        self.skipped_rules += 1
                    self._log_skipped_rule(rule, table_name, skip_reason, timestamp)
            else:
                for rule in table_rules:
                    self.skipped_rules += 1
                    self._log_skipped_rule(rule, table_name, skip_reason, timestamp)
            self._progress_finish_table_rules(table_name, table_rules)
            return
        df = self._get_table_for_rules(table_name)
        if df is None or df.empty:
            print(f'   \x1b[93m[WARN]\x1b[0m Таблица {table_name} пуста после маппинга колонок. Пропускаем...')
            for rule in table_rules:
                self.skipped_rules += 1
                self._log_skipped_rule(rule, table_name, 'Таблица пуста после маппинга колонок', timestamp)
            self._progress_finish_table_rules(table_name, table_rules)
            return
        if (table_name or '').strip().upper() == 'ADRC':
            name1_col = None
            for c in df.columns:
                if str(c).strip().upper() == 'NAME1':
                    name1_col = c
                    break
            if name1_col is None:
                name1_col = self._find_column_alternative(df.columns, 'NAME1', table_name)
            if name1_col is None:
                name1_col = self._find_most_similar_column(df.columns, 'NAME1')
            if name1_col and name1_col in df.columns:
                before = len(df)
                val_str = df[name1_col].astype(str).str.strip().str.upper()
                df = df[val_str != 'RESERVED'].copy()
                dropped = before - len(df)
                if dropped > 0:
                    print(f'   [ADRC] Исключены строки с NAME1=RESERVED: {dropped:,} (осталось {len(df):,})')
                if df.empty:
                    print(f'   \x1b[93m[WARN]\x1b[0m После фильтра NAME1!=RESERVED таблица ADRC пуста. Пропускаем...')
                    if self._parallel_lock:
                        with self._parallel_lock:
                            for rule in table_rules:
                                self.skipped_rules += 1
                                self._log_skipped_rule(rule, table_name, 'Нет строк после исключения NAME1=RESERVED', timestamp)
                    else:
                        for rule in table_rules:
                            self.skipped_rules += 1
                            self._log_skipped_rule(rule, table_name, 'Нет строк после исключения NAME1=RESERVED', timestamp)
                    self._progress_finish_table_rules(table_name, table_rules)
                    return
            else:
                print(f'   [WARN] В ADRC не найдена колонка NAME1, фильтр RESERVED не применён (колонки: {list(df.columns)[:15]})')
        before_empty_filter = len(df)
        empty_mask = fully_empty_rows_mask(df)
        df = df.loc[~empty_mask].copy()
        empty_rows_dropped = before_empty_filter - len(df)
        if empty_rows_dropped > 0:
            print(f'   [{table_name}] Удалено полностью пустых строк: {empty_rows_dropped:,} (осталось {len(df):,})')
        if df.empty:
            print(f'   \x1b[93m[WARN]\x1b[0m После фильтрации пустых строк таблица {table_name} пуста. Пропускаем...')
            if self._parallel_lock:
                with self._parallel_lock:
                    for rule in table_rules:
                        self.skipped_rules += 1
                        self._log_skipped_rule(rule, table_name, 'Таблица пуста после фильтрации', timestamp)
            else:
                for rule in table_rules:
                    self.skipped_rules += 1
                    self._log_skipped_rule(rule, table_name, 'Таблица пуста после фильтрации', timestamp)
            self._progress_finish_table_rules(table_name, table_rules)
            return
        display_row_count = len(df)
        if table_name in self.TABLE_UNIQUE_PARTNER:
            count = getattr(self.memory_manager, 'get_unique_partner_count', lambda t: None)(table_name)
            if count is not None:
                display_row_count = count
            else:
                partner_col = self._find_partner_column(df, table_name=table_name)
                if partner_col and partner_col in df.columns:
                    display_row_count = int(df[partner_col].nunique())
        self._print_table_header(table_name, len(table_rules), display_row_count)
        ausp_split = None
        tn_u = str(table_name or '').strip().upper()
        from utils.material_rule_evaluator import MATERIAL_BPP_AUSP_TABLE, is_material_bpp_ausp_table
        if (tn_u == 'AUSP' or is_material_bpp_ausp_table(tn_u)) and self.load_profile == 'material':
            print(f'   [AUSP] material RPCOMP_53.1/RPCONF_53.1/RPCONF_53.2: таблица {MATERIAL_BPP_AUSP_TABLE}, ATWRT по CABN.ATNAM=CCHBC_BPP_CODE (ATINN 829/868, KLART=001)')
        elif tn_u == 'AUSP':
            ausp_split = self._build_ausp_split(df, table_name)
            if ausp_split:
                total_slices = sum((len(s[0]) for s in ausp_split.values()))
                print(f'   [AUSP] Таблица разбита по ATINN на {len(ausp_split)} срезов (всего строк в срезах: {total_slices:,})')
            else:
                atinn_c, atwrt_c = self._find_ausp_columns(df.columns, table_name)
                names = list(df.columns) if hasattr(df.columns, '__iter__') else []
                suffix = '...' if len(names) > 15 else ''
                print(f'   [AUSP] Не удалось разбить по имени: колонки ATINN/ATWRT не найдены. Заголовки ({len(names)}): {names[:15]}{suffix}')
                self._debug_ausp_columns(df.columns, table_name)
        elif tn_u == self.AUSP_EQUIPMENT_TABLE:
            print(f'   [AUSP_EQUIPMENT] обычная таблица оборудования (загрузка как JEST/V_EQUI, не customer AUSP)')
        if table_name in self.table_handlers:
            is_taxnum_table = str(table_name or '').strip().upper().startswith('DFKKBPTAXNUM')
            rule_codes_in_table = {str(r.get('rule_code') or '').strip() for r in table_rules or [] if r}
            same_row_here = self.TAXNUM_SAME_ROW_RULES & rule_codes_in_table
            if is_taxnum_table:
                print(f'   [DEBUG] {table_name}: кодов правил в таблице: {len(rule_codes_in_table)}, same_row: {same_row_here}')
            if is_taxnum_table and same_row_here:
                standard_rules = [r for r in table_rules if str(r.get('rule_code') or '').strip() in self.TAXNUM_SAME_ROW_RULES]
                handler_rules = [r for r in table_rules if str(r.get('rule_code') or '').strip() not in self.TAXNUM_SAME_ROW_RULES]
                success_count, error_count, suspicious_count = (0, 0, 0)
                if standard_rules:
                    print(f'   [INFO] Правила «same value as other» (в одной строке): стандартный метод ({len(standard_rules)} правил)')
                    s, e, sus = self._process_with_standard_method(table_name, df, standard_rules, timestamp, ausp_split=None)
                    success_count += s
                    error_count += e
                    suspicious_count += sus
                if handler_rules:
                    print(f'   [INFO] Остальные правила DFKKBPTAXNUM: специальный обработчик ({len(handler_rules)} правил)')
                    s, e, sus = self._process_with_table_handler(table_name, df, handler_rules, timestamp)
                    success_count += s
                    error_count += e
                    suspicious_count += sus
            else:
                print(f'   [INFO] Используем специальный обработчик')
                success_count, error_count, suspicious_count = self._process_with_table_handler(table_name, df, table_rules, timestamp)
        else:
            print(f'   [INFO] Используем стандартный метод проверки')
            success_count, error_count, suspicious_count = self._process_with_standard_method(table_name, df, table_rules, timestamp, ausp_split=ausp_split)
        elapsed_time = time.time() - self.table_start_time
        self._print_table_summary(table_name, elapsed_time, success_count, error_count, suspicious_count)
        self._progress_finish_table_rules(table_name, table_rules)
        return (success_count, error_count, suspicious_count)

    def _process_with_table_handler(self, table_name, df, table_rules, timestamp):
        handler_class = self.table_handlers[table_name]
        success_count = 0
        error_count = 0
        suspicious_count = 0
        try:
            # Один JOIN KNA1/BUT020 на таблицу; _process_single_rule сам делает dm_customer_general scope
            df = self._preenrich_table_for_kna1_joins(df, table_name, table_rules)
            if any(self._rule_is_equipment(r) for r in (table_rules or [])):
                before_eq = len(df) if df is not None else 0
                df = self._scope_df_equipment_swerk(df, table_name, f'PREFILTER:{table_name}')
                if df is None or df.empty:
                    print(f'   [WARN] {table_name}: нет строк после SWERK 36*/38*/39* ({before_eq:,} было) — equipment rules skip')
                    for rule in table_rules or []:
                        self.skipped_rules += 1
                        self._log_skipped_rule(
                            rule, table_name,
                            f'{rule.get("rule_code")}: нет строк с SWERK LIKE 36%/38%/39%',
                            timestamp,
                        )
                    self._progress_finish_table_rules(table_name, table_rules)
                    return (0, 0, 0)
            handler = handler_class(table_name, df, self.memory_manager, self)
            handler_base_df = handler.df.copy() if getattr(handler, 'df', None) is not None else df
            total_rules = len(table_rules)
            for i, rule in enumerate(table_rules, 1):
                if self._parallel_lock:
                    with self._parallel_lock:
                        self.processed_rules += 1
                else:
                    self.processed_rules += 1
                rule_code_now = rule.get('rule_code', 'UNKNOWN')
                self.current_rule = rule_code_now
                self._thread_rule_state.current_rule = rule_code_now
                sys.stdout.write(f'\r    [{i:3d}/{total_rules:3d}] {rule_code_now:20} | ')
                sys.stdout.flush()
                self._progress_rule_started(table_name, rule_code_now)
                rule_start_time = time.time()
                handler.df = handler_base_df
                result = handler.validate_rule(rule)
                execution_time = time.time() - rule_start_time
                if result and isinstance(result, dict):
                    error_df_res = result.get('error_df', pd.DataFrame())
                    error_count_result = int(result.get('error_count', result.get('failed', 0)))
                    error_df_res, error_count_result = self._forgive_customer_error_frame(
                        rule_code_now, error_df_res, error_count_result
                    )
                    result['error_df'] = error_df_res if error_df_res is not None else pd.DataFrame()
                    result['error_count'] = error_count_result
                    failed = error_count_result
                    passed = int(result.get('passed', 0))
                    if result.get('total_records') is not None:
                        total_rows = int(result['total_records'])
                    elif result.get('total_evaluated') is not None:
                        total_rows = int(result['total_evaluated'])
                    else:
                        total_rows = passed + failed
                    if passed + failed != total_rows and total_rows > 0:
                        passed = max(total_rows - failed, 0)
                    is_suspicious = self._check_if_suspicious(rule_code_now, error_count_result, total_rows)
                    mass_error = error_count_result > self.MAX_ERRORS_TO_SAVE
                    handler_status = str(result.get('status', '')).strip().upper()
                    not_evaluated = total_rows == 0 and error_count_result == 0
                    exec_failed = not_evaluated or handler_status == 'ОШИБКА ВЫПОЛНЕНИЯ'
                    if error_count_result == 0 and total_rows > 0:
                        success_count += 1
                    elif exec_failed:
                        error_count += 1
                    elif is_suspicious or mass_error:
                        suspicious_count += 1
                    else:
                        error_count += 1
                    self._print_rule_stats(rule_code_now, total_rows, error_count_result, execution_time, is_suspicious, mass_error, not_evaluated=exec_failed)
                    result['check_date'] = timestamp
                    result['passed'] = passed
                    result['failed'] = failed
                    result['total_records'] = total_rows
                    result['total_evaluated'] = total_rows
                    result['error_count'] = error_count_result
                    if self._parallel_lock:
                        with self._parallel_lock:
                            self._append_result(result)
                            if error_count_result > 0:
                                key = f'{rule_code_now}_{table_name}'
                                error_df = result.get('error_df', pd.DataFrame())
                                if error_df is not None and (not error_df.empty):
                                    if len(error_df) > error_count_result * 1.1:
                                        error_df = error_df.head(error_count_result)
                                    self._save_rule_error_with_limit(rule_code_now, table_name, error_df, error_count_result, is_suspicious, total_rows)
                                else:
                                    print(f'      [WARN] {rule_code_now} ({table_name}): найдено {error_count_result:,} ошибок, но error_df пустой — детальный файл не будет создан')
                                    self.rule_errors[key] = {'rule_code': rule_code_now, 'table_name': table_name, 'error_df': pd.DataFrame(), 'error_count': error_count_result, 'is_suspicious': is_suspicious, 'total_rows': total_rows}
                    else:
                        self._append_result(result)
                        if error_count_result > 0:
                            key = f'{rule_code_now}_{table_name}'
                            error_df = result.get('error_df', pd.DataFrame())
                            if error_df is not None and (not error_df.empty):
                                if len(error_df) > error_count_result * 1.1:
                                    error_df = error_df.head(error_count_result)
                                self._save_rule_error_with_limit(rule_code_now, table_name, error_df, error_count_result, is_suspicious, total_rows)
                            else:
                                print(f'      [WARN] {rule_code_now} ({table_name}): найдено {error_count_result:,} ошибок, но error_df пустой — детальный файл не будет создан')
                                self.rule_errors[key] = {'rule_code': rule_code_now, 'table_name': table_name, 'error_df': pd.DataFrame(), 'error_count': error_count_result, 'is_suspicious': is_suspicious, 'total_rows': total_rows}
                    self._progress_rule_finished(table_name, rule_code_now, i)
                elif self._parallel_lock:
                    with self._parallel_lock:
                        self.skipped_rules += 1
                        self._log_skipped_rule(rule, table_name, 'Обработчик вернул неверный формат', timestamp)
                else:
                    self.skipped_rules += 1
                    self._log_skipped_rule(rule, table_name, 'Обработчик вернул неверный формат', timestamp)
                self._progress_rule_finished(table_name, rule_code_now, i)
        except Exception as e:
            print(f'\n   \x1b[91m[ERROR]\x1b[0m Ошибка в обработчике {table_name}: {str(e)}')
            traceback.print_exc()
            if self._parallel_lock:
                with self._parallel_lock:
                    for rule in table_rules:
                        self.skipped_rules += 1
                        self._log_skipped_rule(rule, table_name, f'Ошибка обработчика: {str(e)}', timestamp)
            else:
                for rule in table_rules:
                    self.skipped_rules += 1
                    self._log_skipped_rule(rule, table_name, f'Ошибка обработчика: {str(e)}', timestamp)
            self._progress_finish_table_rules(table_name, table_rules)
        return (success_count, error_count, suspicious_count)

    def _marc_material_numbers(self):
        # Allow-list MATNR для MARA/MAKT/MARC/MVKE. Считается по полной таблице MARC, кэш на время прогона.
        cached = getattr(self, '_marc_matnr_keys', None)
        if cached is not None:
            return cached
        lock = getattr(self, '_equipment_lookup_lock', None)

        def build():
            from utils.material_rule_evaluator import marc_matnr_key_set
            mm = self.memory_manager
            marc = None
            if mm is not None:
                if hasattr(mm, 'ensure_table_loaded'):
                    mm.ensure_table_loaded('MARC', reload_if_empty=True)
                marc = mm.get_table('MARC')
            keys = marc_matnr_key_set(marc if marc is not None else pd.DataFrame())
            self._marc_matnr_keys = keys
            print(f'   [FILTER] MARC.MATNR: {len(keys):,} материалов для материальных таблиц')
            return keys

        if lock is not None:
            with lock:
                cached = getattr(self, '_marc_matnr_keys', None)
                if cached is not None:
                    return cached
                return build()
        return build()

    def _process_with_standard_method(self, table_name, df, table_rules, timestamp, ausp_split=None):
        """Обычный проход правил таблицы через общий валидатор."""
        success_count = 0
        error_count = 0
        suspicious_count = 0
        total_rules = len(table_rules)
        if self.load_profile != 'material':
            df = self._preenrich_table_for_kna1_joins(df, table_name, table_rules)
        if str(table_name or '').strip().upper() == 'MARC':
            from utils.dm_product_plant import apply_ru_marc_plant_scope
            before_plant = len(df) if df is not None else 0
            df, plant_col, plant_skip = apply_ru_marc_plant_scope(df)
            if plant_skip or df is None or df.empty:
                reason = plant_skip or f'нет строк с Plnt/WERKS LIKE 36%/38%/39% ({plant_col}, было {before_plant:,})'
                print(f'   [WARN] {table_name}: {reason} — MARC rules skip')
                for rule in table_rules or []:
                    self.skipped_rules += 1
                    self._log_skipped_rule(rule, table_name, f'{rule.get("rule_code")}: {reason}', timestamp)
                self._progress_finish_table_rules(table_name, table_rules)
                return (0, 0, 0)
            print(
                f'   [FILTER] {table_name}: Plnt/WERKS LIKE 36*/38*/39* [{plant_col}] '
                f'-> {len(df):,}/{before_plant:,}'
            )
        if self.load_profile == 'material':
            from utils.material_rule_evaluator import filter_frame_to_marc_matnrs, material_table_uses_marc_matnr_scope
            if material_table_uses_marc_matnr_scope(table_name):
                before_matnr = len(df) if df is not None else 0
                allowed = self._marc_material_numbers()
                df, matnr_col, matnr_skip = filter_frame_to_marc_matnrs(df, table_name, allowed)
                if matnr_skip or df is None or df.empty:
                    reason = matnr_skip or f'нет MATNR из MARC ({matnr_col}, было {before_matnr:,})'
                    print(f'   [WARN] {table_name}: {reason} — material rules skip')
                    for rule in table_rules or []:
                        self.skipped_rules += 1
                        self._log_skipped_rule(rule, table_name, f'{rule.get("rule_code")}: {reason}', timestamp)
                    self._progress_finish_table_rules(table_name, table_rules)
                    return (0, 0, 0)
                print(
                    f'   [FILTER] {table_name}: MATNR in MARC.MATNR [{matnr_col}] '
                    f'-> {len(df):,}/{before_matnr:,}'
                )
        if any(self._rule_is_equipment(r) for r in (table_rules or [])):
            before_eq = len(df) if df is not None else 0
            df = self._scope_df_equipment_swerk(df, table_name, f'PREFILTER:{table_name}')
            if df is None or df.empty:
                print(f'   [WARN] {table_name}: нет строк после SWERK 36*/38*/39* ({before_eq:,} было) — equipment rules skip')
                for rule in table_rules or []:
                    self.skipped_rules += 1
                    self._log_skipped_rule(
                        rule, table_name,
                        f'{rule.get("rule_code")}: нет строк с SWERK LIKE 36%/38%/39%',
                        timestamp,
                    )
                self._progress_finish_table_rules(table_name, table_rules)
                return (0, 0, 0)
        for i, rule in enumerate(table_rules, 1):
            if self._parallel_lock:
                with self._parallel_lock:
                    self.processed_rules += 1
            else:
                self.processed_rules += 1
            rule_code_now = rule.get('rule_code', 'UNKNOWN')
            self.current_rule = rule_code_now
            self._thread_rule_state.current_rule = rule_code_now
            sys.stdout.write(f'\r    [{i:3d}/{total_rules:3d}] {rule_code_now:20} | ')
            sys.stdout.flush()
            self._progress_rule_started(table_name, rule_code_now)
            rule_start_time = time.time()
            rule_df = df.copy() if str(table_name or '').strip().upper() == 'KNVV' else df
            error_count_result, total_rows = self._process_single_rule(rule, table_name, rule_df, timestamp, ausp_split=ausp_split)
            execution_time = time.time() - rule_start_time
            is_suspicious = self._check_if_suspicious(rule_code_now, error_count_result, total_rows)
            mass_error = error_count_result > self.MAX_ERRORS_TO_SAVE
            not_evaluated = total_rows == 0 and error_count_result == 0
            skip_reason = getattr(self._thread_rule_state, 'skip_reason', None)
            empty_scope_success = bool(getattr(self._thread_rule_state, 'empty_scope_success', False))
            skipped = not_evaluated and bool(skip_reason) and not empty_scope_success
            if error_count_result == 0 and (total_rows > 0 or empty_scope_success):
                success_count += 1
            elif skipped:
                self.skipped_rules += 1
                print(f"      [SKIP] {skip_reason}")
            elif not_evaluated:
                error_count += 1
            elif is_suspicious or mass_error:
                suspicious_count += 1
            else:
                error_count += 1
            self._print_rule_stats(
                rule_code_now, total_rows, error_count_result, execution_time,
                is_suspicious, mass_error, not_evaluated=not_evaluated and not empty_scope_success,
            )
            self._progress_rule_finished(table_name, rule_code_now, i)
        return (success_count, error_count, suspicious_count)

    def _process_single_rule_without_save(self, rule, table_name, df, timestamp):
        return self._process_single_rule(rule, table_name, df, timestamp, save_result=False)

    def _process_single_rule(self, rule, table_name, df, timestamp, save_result=True, ausp_split=None):
        """Одно правило: сужает строки, запускает проверку и записывает результат либо пропуск."""
        import re
        self._last_rule_error = None
        self._last_rule_skip_reason = None
        self._thread_rule_state.skip_reason = None
        self._thread_rule_state.empty_scope_success = False
        self._thread_rule_state.save_result = save_result
        self._current_save_result = save_result
        rule_code_raw = str(rule.get('rule_code', 'UNKNOWN'))
        rule_code = re.sub('[^A-Za-z0-9._-]', '', rule_code_raw).upper()
        rule_description = rule.get('rule_description', 'Unknown rule')
        rule_desc_lower = str(rule_description).lower()
        quality_category = rule.get('quality_category', 'Unknown')
        column_to_check = rule.get('column_name_checked', '')
        value_checked = rule.get('value_checked', '')
        tn = str(table_name or '').strip().upper()
        if rule_code in self.RCCOMP_149_RULES and tn == 'KNVP':
            validator = self._get_validator_for_rule(rule_description, quality_category, {'rule_code': rule_code, 'rule_description': rule_description, 'quality_category': quality_category, 'table_name': table_name, 'matched_column': column_to_check, 'original_column': column_to_check})
            return self._process_rcccomp_149_knvp(rule_code, df, table_name, rule, validator, rule.get('column_name_checked', 'PARVW'), column_to_check, save_result, timestamp)
        if rule_code in self.EQUIPMENT_COOLER_STATUS_MATRIX_RULES and tn == 'JEST':
            return self._process_equipment_cooler_status_matrix(rule_code, df, table_name, rule, save_result, timestamp)
        if rule_code in self.EQUIPMENT_DOOR_EQUIVALENT_MATRIX_RULES and tn == self.AUSP_EQUIPMENT_TABLE:
            return self._process_equipment_door_equivalent_matrix(rule_code, df, table_name, rule, save_result, timestamp)
        if rule_code in self.EQUIPMENT_AUSP_CHAR_COMPLETENESS_RULES and tn == self.AUSP_EQUIPMENT_TABLE:
            return self._process_equipment_ausp_char_completeness(rule_code, df, table_name, rule, save_result, timestamp)
        if rule_code in self.EQUIPMENT_FIELD_COMPLETENESS_RULES and tn == 'V_EQUI':
            return self._process_equipment_field_completeness(rule_code, df, table_name, rule, save_result, timestamp)
        if rule_code in self.EQUIPMENT_FIELD_DATE_FORMAT_RULES and tn == 'V_EQUI':
            return self._process_equipment_field_date_format(rule_code, df, table_name, rule, save_result, timestamp)
        if rule_code in self.EQUIPMENT_FIELD_DATE_PAST_RULES and tn == 'V_EQUI':
            return self._process_equipment_field_date_past(rule_code, df, table_name, rule, save_result, timestamp)
        if rule_code in self.EQUIPMENT_SPELLING_SPECIAL_CHARS_RULES and tn == 'V_EQUI':
            return self._process_equipment_spelling_special_chars(rule_code, df, table_name, rule, save_result, timestamp)
        if rule_code in self.EQUIPMENT_EQKTX_VS_MAKT_RULES and tn == 'V_EQUI':
            return self._process_equipment_eqktx_vs_makt(rule_code, df, table_name, rule, save_result, timestamp)
        if rule_code in self.EQUIPMENT_ALPHANUMERIC_CONTENT_RULES and tn == 'V_EQUI':
            return self._process_equipment_alphanumeric_content(rule_code, df, table_name, rule, save_result, timestamp)
        if tn.startswith('DFKKBPTAXNUM'):
            if rule_code in self.TAXNUM_SAME_ROW_RULES:
                return self._process_taxnum_same_as_other(rule_code, df, table_name, rule, save_result, timestamp)
            handler_cls = self.table_handlers.get(table_name) or self.table_handlers.get(tn)
            if rule_code in self.TAXNUM_FORMAT_RULES and handler_cls is not None:
                try:
                    h = handler_cls(table_name, df, self.memory_manager, self)
                    result = h.validate_rule(rule)
                    if result and isinstance(result, dict):
                        err = int(result.get('failed', result.get('error_count', 0)))
                        tot = int(result.get('total_records', 0))
                        error_df_res, err = self._forgive_customer_error_frame(
                            rule_code, result.get('error_df'), err
                        )
                        result['error_df'] = error_df_res
                        result['failed'] = err
                        result['error_count'] = err
                        if tot:
                            result['passed'] = max(tot - err, 0)
                        if save_result:
                            result['check_date'] = timestamp
                            result['table_name'] = table_name
                            self._append_result(result)
                            if err > 0 and result.get('error_df') is not None:
                                self._save_rule_error_with_limit(rule_code, table_name, result['error_df'], err, self._check_if_suspicious(rule_code, err, tot), tot)
                        return (err, tot)
                except Exception as e:
                    print(f'      [WARN] {rule_code} TaxNumHandler: {e}')
        matched_column = None
        actual_column_to_check = column_to_check
        if (table_name or '').strip().upper() == 'AUSP' and ausp_split:
            atinn_value = self._resolve_ausp_atinn_value(rule)
            if atinn_value and atinn_value in ausp_split:
                df_slice, col_name = ausp_split[atinn_value]
                df = df_slice
                matched_column = col_name
                actual_column_to_check = col_name
                if df.empty:
                    self._log_skipped_rule(rule, table_name, f'Нет строк с ATINN={atinn_value} ({column_to_check})', timestamp)
                    return (0, 0)
                print(f"      [AUSP] Правило → срез ATINN={atinn_value}, колонка '{col_name}', строк: {len(df):,}")
        if not matched_column:
            actual_column_to_check = None
            table_name_norm = str(table_name or '').strip().upper()
            if table_name_norm == 'KNB5' and column_to_check == 'MAHNA':
                actual_column_to_check = column_to_check
                print(f"      [MAP] KNB5: используем column_name_checked '{column_to_check}' напрямую (альтернативы через _find_column_alternative)")
            elif table_name_norm == 'KNB1' and column_to_check in ('AKONT', 'FDGRV', 'ZTERM'):
                actual_column_to_check = column_to_check
                print(f"      [MAP] KNB1: используем column_name_checked '{column_to_check}' (AKONT/FDGRV/ZTERM), альтернативы через _find_column_alternative)")
            elif value_checked and self.column_map:
                table_mapping = None
                tn = str(table_name or '').strip().upper()
                if table_name in self.column_map:
                    table_mapping = self.column_map[table_name]
                else:
                    for k, v in self.column_map.items():
                        if str(k).strip().upper() == tn and isinstance(v, dict):
                            table_mapping = v
                            break
                if table_mapping:
                    logical_keys = sorted((k for k in table_mapping.keys() if not str(k).startswith('_')), key=lambda x: len(str(x)), reverse=True)
                    for logical_name in logical_keys:
                        pattern = f'(?:^|[\\.\\s\\+\\-_])({re.escape(logical_name)})(?:[\\s\\+\\-_\\.]|$)'
                        if re.search(pattern, value_checked, re.IGNORECASE):
                            actual_column_to_check = table_mapping[logical_name]
                            print(f"      [MAP] Найдено логическое имя в value_checked: '{logical_name}' -> '{actual_column_to_check}'")
                            break
            if not actual_column_to_check:
                actual_column_to_check = self._get_mapped_column_name(table_name, column_to_check)
            actual_column_to_check = self._fix_column_name_for_taxnum(actual_column_to_check, table_name)
            print(f"      [COL] Ищем колонку: '{column_to_check}' (value_checked: '{value_checked}') -> '{actual_column_to_check}'")
            matched_column = None
            ausp_filtered, ausp_atwrt_col, ausp_temporary_name = self._apply_ausp_filter(df, column_to_check, table_name, rule=rule)
            if ausp_filtered is not None and ausp_atwrt_col is not None and ausp_temporary_name:
                if ausp_filtered.empty:
                    if self._is_material_ausp_rule(rule):
                        atinn_val = 'CCHBC_BPP_CODE via CABN'
                    else:
                        atinn_val = self._resolve_ausp_atinn_value(rule)
                    if atinn_val is None and column_to_check:
                        m = re.search('ATINN\\s*[=\\(]\\s*(\\d+)', column_to_check or '', re.IGNORECASE)
                        if m:
                            atinn_val = m.group(1)
                    self._log_skipped_rule(rule, table_name, f'Нет строк с ATINN={atinn_val} ({column_to_check})', timestamp)
                    return (0, 0)
                df = ausp_filtered.copy()
                if ausp_atwrt_col in df.columns and ausp_temporary_name != ausp_atwrt_col:
                    df = df.rename(columns={ausp_atwrt_col: ausp_temporary_name})
                matched_column = ausp_temporary_name
                if self._is_material_ausp_rule(rule):
                    print(f"      [AUSP] material: колонка '{matched_column}', строк: {len(df):,}")
                else:
                    print(f"      [AUSP] ATINN отфильтрован, колонка ATWRT временно переименована в '{ausp_temporary_name}', строк: {len(df):,}")
            if (table_name or '').strip().upper() in ('AUSP', self.AUSP_EQUIPMENT_TABLE) and (not matched_column):
                atinn_col, atwrt_col = self._find_ausp_columns(df.columns, table_name)
                if not atinn_col or not atwrt_col:
                    self._log_skipped_rule(rule, table_name, f'В таблице {table_name} не найдены колонки ATINN или ATWRT', timestamp)
                    return (0, 0)
                if self._is_material_ausp_rule(rule):
                    matched_column = atwrt_col
                    print(f"      [AUSP] material: колонка '{atwrt_col}', ATINN из CABN.ATNAM=CCHBC_BPP_CODE, строк: {len(df):,}")
                else:
                    self._log_skipped_rule(rule, table_name, f"Для правила не определено значение ATINN (column_name_checked='{column_to_check}'). Ожидается ATINN_24/27/30/52 или conf_ausp_atinn_mapping.json", timestamp)
                    return (0, 0)
            if not matched_column:
                matched_column = self._resolve_column_for_rule(df, actual_column_to_check, table_name)
            if not matched_column and actual_column_to_check != column_to_check:
                matched_column = self._resolve_column_for_rule(df, column_to_check, table_name)
            if not matched_column:
                matched_column = self._find_most_similar_column(df.columns, actual_column_to_check)
                if not matched_column:
                    self._log_skipped_rule(rule, table_name, f"Колонка '{actual_column_to_check}' не найдена", timestamp)
                    return (0, 0)
        rule_info = {'table_name': table_name, 'rule_code': rule_code, 'rule_description': rule_description, 'quality_category': quality_category, 'matched_column': matched_column, 'original_column': column_to_check, 'actual_column_searched': actual_column_to_check}
        validator = self._get_validator_for_rule(rule_description, quality_category, rule_info)
        is_recon_1131 = self._normalize_rule_code(rule_code) == 'RCCONF_113.1' or ('recon' in rule_desc_lower and 'account group' in rule_desc_lower)
        if rule_code == 'RCCONF_24.1' and (not isinstance(validator, ConformityValidator)):
            print(f'      [WARN] RCCONF_24.1: выбран {validator.__class__.__name__}, принудительно ConformityValidator')
            validator = ConformityValidator(rule_info)
        if rule_code == 'RCCONF_119.2' and (not isinstance(validator, PaymentTermsConsistencyValidator)):
            print(f'      [WARN] RCCONF_119.2: выбран {validator.__class__.__name__}, принудительно переключаем на PaymentTermsConsistencyValidator')
            validator = PaymentTermsConsistencyValidator(rule_info)
        if is_recon_1131 and (not isinstance(validator, ReconAccountConsistencyValidator)):
            print(f'      [WARN] RCCONF_113.1: выбран {validator.__class__.__name__}, принудительно переключаем на ReconAccountConsistencyValidator')
            validator = ReconAccountConsistencyValidator(rule_info)
        if rule_code == 'RCCONF_119.2':
            print(f'      [DEBUG] RCCONF_119.2: validator={validator.__class__.__name__}')
        if is_recon_1131:
            print(f'      [DEBUG] RCCONF_113.1: validator={validator.__class__.__name__}')
        params = {}
        need_second_column = False
        if rule_code == 'RCCONF_119.2' or is_recon_1131:
            need_second_column = False
        elif isinstance(validator, CrossColumnEqualityValidator) or isinstance(validator, CrossColumnEqualityCheckValidator):
            need_second_column = True
        if str(rule_code or '').strip().upper().startswith('RP'):
            from utils.material_rule_evaluator import MATERIAL_RULE_CODES
            if rule_code in MATERIAL_RULE_CODES:
                need_second_column = False
        if rule_code == 'RCCONF_119.2':
            print(f'      [DEBUG] RCCONF_119.2: need_second_column={need_second_column}')
        if is_recon_1131:
            print(f'      [DEBUG] RCCONF_113.1: need_second_column={need_second_column}')
        if need_second_column:
            technical_def = rule.get('technical_definition_RU', '')
            if isinstance(technical_def, list):
                technical_def = ' '.join((str(x) for x in technical_def))
            value_checked = rule.get('value_checked', '')
            second_column_candidate = None
            if table_name == 'BUT000' and rule_code in ('RCCONF_15.2.1', 'RCCONF_15.2.2', 'RCCONF_15.2.3', 'RCCONF_14.1.1', 'RCCONF_14.1.2', 'RCCONF_13.2'):
                second_by_rule = {'RCCONF_15.2.1': 'NAME_ORG1', 'RCCONF_15.2.2': 'NAME_ORG2', 'RCCONF_15.2.3': 'NAME_ORG3', 'RCCONF_14.1.1': 'NAME_ORG1', 'RCCONF_14.1.2': 'NAME_ORG2', 'RCCONF_13.2': 'NAME_ORG1'}
                wanted = second_by_rule.get(rule_code)
                if wanted:
                    found = self._resolve_column_for_rule(df, wanted, table_name) or (wanted if wanted in df.columns else None)
                    if not found:
                        for c in df.columns:
                            if c.upper() == wanted.upper():
                                found = c
                                break
                    if found:
                        params['second_column'] = found
                        print(f"      [COL] Вторая колонка по коду правила {rule_code}: '{found}'")
            if not params.get('second_column') and str(table_name or '').strip().upper().startswith('DFKKBPTAXNUM'):
                is_tax_same_as_other = rule_code in self.TAXNUM_SAME_ROW_RULES or (technical_def and ('tax_0_value OR' in technical_def or '= tax_0_value OR' in technical_def or '= tax_1_value OR' in technical_def))
                if is_tax_same_as_other and matched_column:
                    tax_like = [c for c in df.columns if c != matched_column and (re.match('^tax_\\d+_value$', str(c), re.I) or re.match('^tax_\\d+$', str(c), re.I) or (str(c).upper().startswith('TAXNUM') and str(c).upper() != matched_column.upper()))]
                    if not tax_like:
                        col_upper = {str(c).strip().upper(): c for c in df.columns}
                        for i in range(0, 7):
                            for cand in (f'tax_{i}_value', f'tax_{i}', f'TAXNUM{i}', f'TAXNUM_{i}'):
                                if cand.upper() in col_upper:
                                    c = col_upper[cand.upper()]
                                    if c != matched_column and c not in tax_like:
                                        tax_like.append(c)
                                    break
                            else:
                                for c in df.columns:
                                    cu = str(c).upper().replace(' ', '').replace('_', '')
                                    if (f'TAX{i}VALUE' in cu or f'TAXNUM{i}' in cu) and c != matched_column and (c not in tax_like):
                                        tax_like.append(c)
                                        break
                    if tax_like:
                        params['other_columns'] = tax_like
                        print(f"      [COL] TAXNUM «same as other»: проверяем '{matched_column}' против {len(tax_like)} колонок: {[str(c) for c in tax_like[:5]]}{('...' if len(tax_like) > 5 else '')}")
            first_num = None
            if value_checked:
                first_match = re.search('organization_(\\d+)_name', value_checked)
                if first_match:
                    first_num = first_match.group(1)
            if not params.get('second_column') and technical_def:
                name_org_pattern = 'NAME_ORG(\\d+)'
                name_org_matches = re.findall(name_org_pattern, technical_def, re.IGNORECASE)
                if name_org_matches:
                    name_org_comparison = re.search('NAME_ORG(\\d+)\\s*=\\s*NAME_ORG(\\d+)', technical_def, re.IGNORECASE)
                    if name_org_comparison:
                        col1_num = name_org_comparison.group(1)
                        col2_num = name_org_comparison.group(2)
                        matched_num = None
                        if matched_column and 'ORG' in matched_column.upper():
                            matched_num_match = re.search('ORG(\\d+)', matched_column.upper())
                            if matched_num_match:
                                matched_num = matched_num_match.group(1)
                        if matched_num == col1_num:
                            second_col_name = f'NAME_ORG{col2_num}'
                        elif matched_num == col2_num:
                            second_col_name = f'NAME_ORG{col1_num}'
                        elif matched_column and matched_column.upper() == f'NAME_ORG{col1_num}':
                            second_col_name = f'NAME_ORG{col2_num}'
                        else:
                            second_col_name = f'NAME_ORG{col1_num}'
                        if second_col_name in df.columns:
                            params['second_column'] = second_col_name
                            print(f"      [COL] Вторая колонка из technical_definition (прямое имя): '{second_col_name}'")
                    if not params.get('second_column'):
                        matched_num = None
                        if matched_column and 'ORG' in matched_column.upper():
                            matched_num_match = re.search('ORG(\\d+)', matched_column.upper())
                            if matched_num_match:
                                matched_num = matched_num_match.group(1)
                        for num in name_org_matches:
                            if matched_num and num != matched_num:
                                candidate = f'NAME_ORG{num}'
                                if candidate in df.columns:
                                    params['second_column'] = candidate
                                    print(f"      [COL] Вторая колонка из technical_definition (прямое имя): '{candidate}'")
                                    break
                if not params.get('second_column'):
                    pattern = 'organization_(\\d+)_name'
                    matches = re.findall(pattern, technical_def)
                    if matches:
                        comparison_pattern = 'organization_(\\d+)_name\\s*=\\s*organization_(\\d+)_name'
                        comparison_match = re.search(comparison_pattern, technical_def)
                        if comparison_match:
                            col1_num = comparison_match.group(1)
                            col2_num = comparison_match.group(2)
                            if col1_num == first_num:
                                second_num = col2_num
                            elif col2_num == first_num:
                                second_num = col1_num
                            else:
                                second_num = col2_num
                            second_logical = f'organization_{second_num}_name'
                            second_column_candidate = self._get_mapped_column_name(table_name, second_logical)
                            resolved = self._resolve_column_for_rule(df, second_column_candidate, table_name)
                            if not resolved and second_column_candidate:
                                for c in df.columns:
                                    if c.upper() == second_column_candidate.upper():
                                        resolved = c
                                        break
                            if resolved:
                                params['second_column'] = resolved
                                print(f"      [COL] Вторая колонка из сравнения в technical_definition: '{second_logical}' -> '{resolved}'")
                        if not params.get('second_column'):
                            for match_num in matches:
                                if match_num != first_num:
                                    second_logical = f'organization_{match_num}_name'
                                    second_column_candidate = self._get_mapped_column_name(table_name, second_logical)
                                    resolved = self._resolve_column_for_rule(df, second_column_candidate, table_name)
                                    if not resolved and second_column_candidate:
                                        for c in df.columns:
                                            if c.upper() == second_column_candidate.upper():
                                                resolved = c
                                                break
                                    if resolved:
                                        params['second_column'] = resolved
                                        print(f"      [COL] Вторая колонка из technical_definition: '{second_logical}' -> '{resolved}'")
                                        break
                    if not params.get('second_column'):
                        desc_lower = rule_description.lower()
                        second_logical = None
                        if 'cannot be the same as name 2' in desc_lower or 'cannot be the same as name2' in desc_lower:
                            second_logical = 'organization_2_name'
                        elif 'cannot be the same as name 3' in desc_lower or 'cannot be the same as name3' in desc_lower:
                            second_logical = 'organization_3_name'
                        elif 'cannot be the same as name 4' in desc_lower or 'cannot be the same as name4' in desc_lower:
                            second_logical = 'organization_4_name'
                        elif 'cannot be the same as name 1' in desc_lower or 'cannot be the same as name1' in desc_lower:
                            second_logical = 'organization_1_name'
                        elif 'equals name 2' in desc_lower or 'equals name2' in desc_lower:
                            second_logical = 'organization_2_name'
                        elif 'equals name 3' in desc_lower or 'equals name3' in desc_lower:
                            second_logical = 'organization_3_name'
                        elif 'equals name 4' in desc_lower or 'equals name4' in desc_lower:
                            second_logical = 'organization_4_name'
                        elif 'equals name 1' in desc_lower or 'equals name1' in desc_lower:
                            second_logical = 'organization_1_name'
                        elif ('name 2' in desc_lower or 'name2' in desc_lower) and first_num != '2':
                            second_logical = 'organization_2_name'
                        elif ('name 3' in desc_lower or 'name3' in desc_lower) and first_num != '3':
                            second_logical = 'organization_3_name'
                        elif ('name 4' in desc_lower or 'name4' in desc_lower) and first_num != '4':
                            second_logical = 'organization_4_name'
                        elif ('name 1' in desc_lower or 'name1' in desc_lower) and first_num != '1':
                            second_logical = 'organization_1_name'
                        if second_logical:
                            second_column_candidate = self._get_mapped_column_name(table_name, second_logical)
                            resolved = self._resolve_column_for_rule(df, second_column_candidate, table_name)
                            if not resolved and second_column_candidate:
                                for c in df.columns:
                                    if c.upper() == second_column_candidate.upper():
                                        resolved = c
                                        break
                            if resolved:
                                params['second_column'] = resolved
                                print(f"      [COL] Вторая колонка из описания правила: '{second_logical}' -> '{resolved}'")
            if not params.get('second_column'):
                second_column = self._extract_second_column_from_description(rule_code, rule_description, df.columns, matched_column, table_name)
                if second_column and second_column in df.columns:
                    params['second_column'] = second_column
                    print(f"      [COL] Вторая колонка из описания: '{second_column}'")
            if not params.get('second_column') and (not params.get('other_columns')):
                self._log_failed_rule(rule, table_name, f"Не найдена вторая колонка для сравнения в правиле '{rule_description}'", timestamp)
                return (0, 0)
        df_to_validate = df
        if str(table_name or '').strip().upper() == 'ADRC':
            mapped_adrc = self._get_table_for_rules('ADRC')
            if mapped_adrc is not None and (not mapped_adrc.empty):
                df_to_validate = mapped_adrc
                df = mapped_adrc
        taxnum_baseline_total = None
        if str(table_name or '').strip().upper().startswith('DFKKBPTAXNUM'):
            typ = self._get_dfkkbptaxnum_type_from_table(table_name)
            if typ is not None:
                df_to_validate, taxnum_baseline_total = self._scope_dfkkbptaxnum_by_taxtype(df_to_validate, table_name)
                if df_to_validate.empty:
                    self._log_skipped_rule(rule, table_name, f'Нет строк с Tax_Number_Category=RU{typ}', timestamp)
                    return (0, 0)
        if str(table_name or '').strip().upper() == 'ADRC':
            name1_col = None
            for c in df_to_validate.columns:
                if str(c).strip().upper() == 'NAME1':
                    name1_col = c
                    break
            if name1_col is None:
                name1_col = self._find_column_alternative(df_to_validate.columns, 'NAME1', table_name)
            if name1_col and name1_col in df_to_validate.columns:
                reserved_mask = df_to_validate[name1_col].astype(str).str.strip().str.upper() == 'RESERVED'
                if reserved_mask.any():
                    before_adrc = len(df_to_validate)
                    df_to_validate = df_to_validate[~reserved_mask].copy()
                    print(f'      [FILTER] ADRC: скип строк с NAME1=RESERVED (как пустые) — {reserved_mask.sum():,} исключено, к оценке {len(df_to_validate):,} из {before_adrc:,}')
                if df_to_validate.empty:
                    self._log_skipped_rule(rule, table_name, 'Нет данных после исключения NAME1=RESERVED', timestamp)
                    return (0, 0)
        technical_def = rule.get('technical_definition_RU', '')
        if isinstance(technical_def, list):
            technical_def = ' '.join((str(x) for x in technical_def))
        if technical_def and ('contact_medium_type' in technical_def or 'source' in technical_def or rule_code in ['RCCONF_38.3', 'RCCONF_38.5', 'RCCONF_39.3', 'RCCONF_39.3.2', 'RCCONF_39.5', 'RCCONF_39.5.2', 'RCCOMP_369.1', 'RCCONF_369.1', 'RCCOMP_375.1', 'RCCOMP_375.1.2']):
            df_to_validate = self._apply_conditional_filter(df_to_validate, technical_def, rule_code, table_name)
            if df_to_validate.empty:
                self._log_skipped_rule(rule, table_name, 'Нет данных, соответствующих условиям правила', timestamp)
                return (0, 0)
        if str(table_name or '').strip().upper() == 'ADR2':
            if str(rule_code or '').strip().upper() in self.ADR2_PHONE_EMPTY_PERS_RULES:
                extra_tables = ['BUT020', 'KNA1', 'KNVV']
                if str(rule_code or '').strip().upper() in self.ADR2_SEASONAL_MISSING_PHONE_RULES:
                    extra_tables.extend(['AUSP', 'AUSP_577', 'AUSP577'])
                self._ensure_tables_for_rule(extra_tables, rule_code)
            if str(rule_code or '').strip().upper() in self.ADR2_NON_BLOCKED_MOBILE_RULES:
                df_to_validate = self._filter_adr2_non_blocked_customers(df_to_validate, rule_code, table_name)
                df = df_to_validate
                if df_to_validate.empty:
                    self._log_skipped_rule(rule, table_name, 'Нет строк ADR2 после фильтра по KNA1.AUFSD', timestamp)
                    return (0, 0)
            elif str(rule_code or '').strip().upper() in self.ADR2_RCCOMP_375_1_RULES:
                # RCCOMP_375.1: central KNA1.AUFSD, включая блок S
                df_to_validate = self._filter_adr2_rccomp_375_1_scope_by_kna1_aufsd(df_to_validate, rule_code, table_name)
                df = df_to_validate
                if df_to_validate.empty:
                    self._log_skipped_rule(rule, table_name, 'Нет строк ADR2 после фильтра по central KNA1.AUFSD (non-blocked)', timestamp)
                    return (0, 0)
            if str(rule_code or '').strip().upper() in self.ADR2_PHONE_EMPTY_PERS_RULES and not df_to_validate.empty:
                df_to_validate, knvv_skip = self._filter_phone_knvv_main_sales(df_to_validate, rule_code)
                df = df_to_validate
                if knvv_skip:
                    self._log_skipped_rule(rule, table_name, knvv_skip, timestamp)
                    return (0, 0)
                if df_to_validate.empty:
                    self._log_skipped_rule(rule, table_name, f'{rule_code}: нет клиентов KNVV VTWEG/SPART 01/01 без 04/02', timestamp)
                    return (0, 0)
            before_dedup = len(df_to_validate)
            df_to_validate = self._dedupe_adr2_by_partner(df_to_validate, log_prefix=f'      [{rule_code}] ')
            df = df_to_validate
            if before_dedup > 0 and df_to_validate.empty:
                self._log_skipped_rule(rule, table_name, 'Нет строк ADR2 после дедупликации по PARTNER', timestamp)
                return (0, 0)
        if rule_code == 'RCCOMP_180.1' and str(table_name or '').strip().upper() == 'BUT0BK':
            before_cnt = len(df_to_validate)
            df_to_validate = self._scope_but0bk_to_kna1_partners(df_to_validate, table_name, rule_code)
            print(f'      [FILTER] {rule_code}: scope партнёры из KNA1 -> {len(df_to_validate):,} из {before_cnt:,}')
            if df_to_validate.empty:
                self._log_skipped_rule(rule, table_name, 'Нет строк BUT0BK для партнёров из KNA1', timestamp)
                return (0, 0)
            if matched_column in df_to_validate.columns:
                banks_norm = df_to_validate[matched_column].astype(str).str.strip().str.upper()
                ru_mask = banks_norm == 'RU'
                ru_cnt = int(ru_mask.sum())
                before_ru = len(df_to_validate)
                df_to_validate = df_to_validate[ru_mask].copy()
                print(f"      [FILTER] {rule_code}: учитываем только BANKS='RU' -> {ru_cnt:,} из {before_ru:,}")
                if df_to_validate.empty:
                    print(f"      [FILTER] {rule_code}: нет строк с BANKS='RU' -> ошибок = 0")
                    return (0, 0)
            params['allowed_values'] = ['RU']
        needs_account_group_code = False
        if technical_def and table_name != 'KNA1':
            technical_def_lower = technical_def.lower()
            if 'account_group_code' in technical_def_lower or 'accountgroupcode' in technical_def_lower.replace(' ', '').replace('_', '') or 'ktokd' in technical_def_lower:
                needs_account_group_code = True
        if needs_account_group_code:
            rule_u = str(rule_code or '').strip().upper()
            if rule_u in self.RULES_LOT_GC_ADR_BUT020 and self._is_lot_gc_adr_table(table_name):
                print(f'      [JOIN] [{self.CHECKER_BUILD_ID}] {rule_code} — LOT_GC_ADR.ADRNR → BUT020.Addr.No. → PARTNER → KNA1')
                df_to_validate = self._join_kna1_ktokd_lot_gc_adr_via_but020(df_to_validate, table_name, rule_code)
                if rule_u.startswith('RCCOMP_'):
                    # Completeness: ещё central_order_block из KNA1.AUFSD по PARTNER
                    partner_col = next((c for c in df_to_validate.columns if str(c).strip().upper() == 'PARTNER'), None)
                    if partner_col:
                        df_to_validate = self._add_order_block_code_from_kna1_customer(df_to_validate, table_name, rule_code, partner_col)
            elif rule_code == 'RCCONF_24.1' and self._is_adrc_table(table_name):
                print(f'      [JOIN] [{self.CHECKER_BUILD_ID}] RCCONF_24.1 — принудительный путь ADRC→BUT020→KNA1 (CLIENT запрещён)')
                df_to_validate = self._join_kna1_ktokd_rconf_24_1_adrc(df_to_validate, table_name, rule_code)
            else:
                df_to_validate = self._add_account_group_code_from_kna1(df_to_validate, table_name, rule_code)
            if rule_u in self.RULES_LOT_GC_ADR_BUT020 and self._is_lot_gc_adr_table(table_name):
                ag_col = self._find_account_group_column(df_to_validate)
                if not ag_col:
                    self._log_skipped_rule(rule, table_name, f'{rule_code}: account_group_code (KTOKD) не получен после JOIN LOT_GC_ADR->BUT020->KNA1', timestamp)
                    return (0, 0)
            if rule_code == 'RCCONF_24.1' and self._is_adrc_table(table_name):
                ag_col = self._find_account_group_column(df_to_validate)
                if not ag_col:
                    self._log_skipped_rule(rule, table_name, 'RCCONF_24.1: account_group_code (KTOKD) не получен после JOIN ADRC->BUT020->KNA1', timestamp)
                    return (0, 0)
                from utils.sap_account_keys import norm_sap_account_group
                if int((df_to_validate[ag_col].apply(norm_sap_account_group) != '').sum()) == 0:
                    self._log_skipped_rule(rule, table_name, 'RCCONF_24.1: KTOKD пустой у всех строк после JOIN ADRC->BUT020->KNA1', timestamp)
                    return (0, 0)
            if str(rule_code).strip().upper() in self.RULES_KTOKD_ONLY_9038_SCOPE:
                before_scope = len(df_to_validate)
                df_to_validate = self._filter_rows_only_ktokd_9038(df_to_validate, rule_code)
                skipped_non_9038 = before_scope - len(df_to_validate)
                print(f"      [FILTER] {rule_code}: только account_group_code='9038' -> {len(df_to_validate):,} из {before_scope:,} (пропущено не 9038: {skipped_non_9038:,})")
                if df_to_validate.empty:
                    st = getattr(self, '_last_kna1_join_stats', {}) or {}
                    self._log_skipped_rule(rule, table_name, f"Нет строк KNB1 с KTOKD=9038 из KNA1. После JOIN: {st.get('rows_after_join', before_scope):,} строк; с заполненным KTOKD: {st.get('filled_ktokd', '?')}; с KTOKD=9038: {st.get('n9038', 0):,}. Проверьте JOIN KNB1.Customer=KNA1.Customer и поле Group_1.", timestamp)
                    return (0, 0)
                df_to_validate = self._attach_kna1_ktokd_export_columns(df_to_validate, rule_code)
            elif self._normalize_rule_code(rule_code) in self.RULES_ERROR_EXPORT_KNA1_KTOKD:
                df_to_validate = self._attach_kna1_ktokd_export_columns(df_to_validate, rule_code)
            if is_recon_1131:
                has_account_group = any((str(c).strip().lower() in ('account_group_code', 'b.account_group_code', 'ktokd') for c in df_to_validate.columns))
                if not has_account_group:
                    print('      [SKIP] RCCONF_113.1: account_group_code не доступен после JOIN (memory/SQLite), правило пропущено')
                    self._log_skipped_rule(rule, table_name, 'RCCONF_113.1 skipped: account_group_code (KTOKD) not available after KNA1 join', timestamp)
                    return (0, 0)
        # dm_customer_general → жёстко только KTOKD=9038 (для всех таблиц с этим datamart)
        if self._rule_uses_dm_customer_general(rule):
            scoped = self._scope_df_to_ktokd_9038_for_dm_customer_general(df_to_validate, table_name, rule_code, rule, timestamp)
            if scoped is None:
                return (0, 0)
            df_to_validate = scoped
        if str(table_name or '').strip().upper() == 'KNVV':
            scope_source = df_to_validate
            if rule_code == 'RCCONF_153.4':
                full_knvv = self._get_table_for_rules('KNVV')
                if full_knvv is not None and (not full_knvv.empty):
                    scope_source = full_knvv
            before_knvv_scope = len(scope_source)
            df_to_validate = self._apply_knvv_dm_sales_org_scope(scope_source, rule_code, table_name)
            if before_knvv_scope > 0 and df_to_validate.empty:
                if rule_code == 'RCCONF_153.4':
                    skip_msg = 'RCCONF_153.4: нет строк KNVV с VTWEG/DChl=04 и SPART/Dv=02 (проверьте колонки и значения в дампе)'
                else:
                    skip_msg = 'Нет строк KNVV в scope dm_customer_sales_org (VTWEG=01, SPART=01; exclude SOrg 3600/3900; exclude order_block S,NH,S3,S4,SY,U,R,PR; exclude KDGRP=ZIN)'
                self._log_skipped_rule(rule, table_name, skip_msg, timestamp)
                return (0, 0)
        if rule_code == 'RCCONF_371.2' and str(table_name or '').strip().upper() == 'BUT051':
            df_to_validate = self._add_central_order_block_code_from_kna1(df_to_validate, table_name, rule_code)
            block_col = next((c for c in df_to_validate.columns if str(c).strip().lower() == 'central_order_block_code'), None)
            if not block_col:
                self._log_skipped_rule(rule, table_name, 'Для RCCONF_371.2 не удалось получить central_order_block_code (KNA1.AUFSD)', timestamp)
                return (0, 0)
            pafkt_norm = df_to_validate[matched_column].astype(str).str.strip()
            block_norm = df_to_validate[block_col].astype(str).str.strip().str.upper()
            eval_mask = (pafkt_norm != '') & (block_norm == 'M')
            before_count = len(df_to_validate)
            df_to_validate = df_to_validate[eval_mask].copy()
            print(f"      [FILTER] RCCONF_371.2 scope: PAFKT not null AND central_order_block_code='M' -> {len(df_to_validate):,} из {before_count:,}")
            if df_to_validate.empty:
                self._log_skipped_rule(rule, table_name, "Нет строк для оценки RCCONF_371.2 после фильтра PAFKT + central_order_block_code='M'", timestamp)
                return (0, 0)
            params['allowed_values'] = ['0001', '0002', '0003', '0004', '0005', '0006', '0007', '0008', '0009', '0010', 'DF', 'F1', 'F2', 'F3', 'F4', 'F5', 'FX', 'Z1', 'Z2', 'Z3', 'Z4', 'Z5', 'Z6', 'Z7']
        from utils.material_rule_evaluator import (
            MATERIAL_RULE_CODES,
            evaluate_material_rule,
            format_small_scope_comment,
        )
        if rule_code in MATERIAL_RULE_CODES:
            if not matched_column or matched_column not in df_to_validate.columns:
                self._log_skipped_rule(
                    rule,
                    table_name,
                    f'{rule_code}: колонка {column_to_check} не найдена в {table_name}',
                    timestamp,
                )
                return (0, 0)

            def _material_table_loader(requested_table):
                from utils.material_rule_evaluator import AUSP_TABLE_NAMES_SENTINEL, TABLE_NAMES_SENTINEL
                if str(requested_table or '').strip() == AUSP_TABLE_NAMES_SENTINEL:
                    return self._list_material_ausp_table_names()
                if str(requested_table or '').strip() == TABLE_NAMES_SENTINEL:
                    names = []
                    getter = getattr(self.memory_manager, '_get_all_table_names', None)
                    if callable(getter):
                        try:
                            names = list(getter() or [])
                        except Exception:
                            names = []
                    return pd.DataFrame({'name': names})
                cache_key = str(requested_table or '').strip().upper()
                cached = self._material_rule_table_cache.get(cache_key)
                if cached is not None:
                    return cached
                loaded = None
                if cache_key == 'AUSP_MATERIAL' and hasattr(self.memory_manager, 'get_or_build_ausp_material_bpp'):
                    loaded = self.memory_manager.get_or_build_ausp_material_bpp()
                if cache_key == 'AUSP' and self.load_profile == 'material' and hasattr(self.memory_manager, 'get_or_build_material_ausp_slice'):
                    loaded = self.memory_manager.get_or_build_material_ausp_slice()
                if loaded is None or (hasattr(loaded, 'empty') and loaded.empty):
                    loaded = self.memory_manager.get_table(requested_table)
                    if (loaded is None or loaded.empty) and hasattr(self.memory_manager, 'ensure_table_loaded'):
                        self.memory_manager.ensure_table_loaded(requested_table, reload_if_empty=True)
                        loaded = self.memory_manager.get_table(requested_table)
                if loaded is not None and not loaded.empty:
                    loaded = self._apply_rule_time_column_map(loaded.copy(), requested_table)
                    from utils.material_rule_evaluator import filter_frame_to_marc_matnrs, material_table_uses_marc_matnr_scope
                    if material_table_uses_marc_matnr_scope(requested_table):
                        scoped, matnr_col, skip_reason = filter_frame_to_marc_matnrs(
                            loaded, requested_table, self._marc_material_numbers()
                        )
                        if skip_reason and matnr_col is None:
                            print(f'      [WARN] {requested_table}: {skip_reason}, колонки: {list(loaded.columns)[:12]}')
                        else:
                            loaded = scoped
                    self._material_rule_table_cache[cache_key] = loaded
                return loaded

            evaluation = evaluate_material_rule(
                df_to_validate,
                table_name,
                rule_code,
                matched_column,
                _material_table_loader,
            )
            scoped = evaluation.get('df')
            skip_reason = evaluation.get('skip_reason')
            scope_comment = format_small_scope_comment(rule_code, evaluation.get('stats') or {}, skip_reason or '')
            if skip_reason and evaluation.get('no_rows_after_filters'):
                self._log_empty_scope_success(rule, table_name, timestamp, comment=scope_comment)
                return (0, 0)
            if skip_reason:
                self._log_skipped_rule(rule, table_name, skip_reason, timestamp)
                return (0, 0)
            ok_mask = evaluation['ok_mask']
            error_mask = ~ok_mask
            error_count = int(error_mask.sum())
            total_rows = int(len(scoped))
            n_ok = int(ok_mask.sum())
            stats = evaluation.get('stats') or {}
            stats_text = ', '.join(f'{key}={value}' for key, value in stats.items() if value not in (None, ''))
            print(f'      [CHECK] {rule_code}: оценено {total_rows:,}, OK={n_ok:,}, ошибки={error_count:,}; {stats_text}')
            error_description = evaluation['error_description']
            error_df = validator._prepare_error_dataframe(scoped, error_mask, 'CONFORMITY', error_description) if error_count > 0 else None
            is_suspicious = self._check_if_suspicious(rule_code, error_count, total_rows)
            if save_result:
                rule_info = {
                    'rule_code': rule_code,
                    'rule_description': rule.get('rule_description', 'Unknown rule'),
                    'quality_category': rule.get('quality_category', 'Unknown'),
                    'table_name': table_name,
                    'original_column': column_to_check,
                    'matched_column': matched_column,
                }
                if self._parallel_lock:
                    with self._parallel_lock:
                        self._save_rule_result(rule_info, total_rows, error_count, 0, timestamp, is_suspicious, scope_comment=scope_comment)
                        self._save_rule_error_with_limit(rule_code, table_name, error_df, error_count, is_suspicious, total_rows=total_rows)
                else:
                    self._save_rule_result(rule_info, total_rows, error_count, 0, timestamp, is_suspicious, scope_comment=scope_comment)
                    self._save_rule_error_with_limit(rule_code, table_name, error_df, error_count, is_suspicious, total_rows=total_rows)
            elif error_df is not None and (not error_df.empty):
                if self._parallel_lock:
                    with self._parallel_lock:
                        self._save_rule_error_with_limit(rule_code, table_name, error_df, error_count, is_suspicious, total_rows=total_rows)
                else:
                    self._save_rule_error_with_limit(rule_code, table_name, error_df, error_count, is_suspicious, total_rows=total_rows)
            return (error_count, total_rows)
        if rule_code in ['RCCONF_39.5', 'RCCONF_39.5.2'] and matched_column and (matched_column in df_to_validate.columns):
            before_filter_count = len(df_to_validate)
            col_series = df_to_validate[matched_column]
            null_or_empty = col_series.isna() | (col_series.astype(str).str.strip() == '') | col_series.astype(str).str.strip().str.lower().isin(['none', 'null', 'nan', 'na'])
            after_filter_count = (~null_or_empty).sum()
            dropped = before_filter_count - after_filter_count
            if self.debug and before_filter_count > 0:
                null_count = col_series.isna().sum()
                empty_str = (col_series.astype(str).str.strip() == '').sum()
                null_like = col_series.astype(str).str.strip().str.lower().isin(['null', 'nan', 'none', '']).sum()
                print(f'      [DEBUG] {rule_code}: до фильтра — всего строк={before_filter_count}, isna()={null_count}, empty_str={empty_str}, null_like={null_like}')
                if null_or_empty.any():
                    sample_null = col_series[null_or_empty].head(3).tolist()
                    print(f'      [DEBUG] {rule_code}: примеры отброшенных (NULL/пустых): {sample_null}')
            df_to_validate = df_to_validate[~null_or_empty].copy()
            print(f'      [FILTER] {rule_code}: только непустые {matched_column} — {len(df_to_validate):,} из {before_filter_count:,} (исключено {dropped:,})')
            if self.debug and len(df_to_validate) > 0:
                sample_filled = df_to_validate[matched_column].head(5).tolist()
                print(f'      [DEBUG] {rule_code}: в валидатор передано строк: {len(df_to_validate):,}, первые 5 TEL_NUMBER: {sample_filled}')
            if df_to_validate.empty:
                self._log_skipped_rule(rule, table_name, 'Нет записей с заполненным TEL_NUMBER для проверки формата', timestamp)
                return (0, 0)
        try:
            if rule_code == 'RCCOMP_180.1' and str(table_name or '').strip().upper() == 'BUT0BK':
                total_rows = len(df_to_validate)
                result = {'rule_code': rule_code, 'rule_description': rule_description, 'quality_category': quality_category, 'table_name': table_name, 'column_checked': column_to_check, 'matched_column': matched_column, 'total_records': total_rows, 'passed': total_rows, 'failed': 0, 'success_rate_%': 100.0 if total_rows > 0 else 0, 'execution_time_sec': 0, 'check_date': timestamp, 'status': 'УСПЕШНО', 'status_color': 'green', 'error_file': 'Нет', 'comments': ''}
                self._append_result(result)
                return (0, total_rows)
            if rule_code == 'RCCONF_143.7':
                ref_table_name = self._get_reference_table_for_rule(rule_code, 'RCCONF_143.7_reference_table') or 'TVBVK'
                print(f"      [REF] Правило {rule_code}: данные в KNVV, справочник допустимых пар VKGRP+VKBUR: '{ref_table_name}' (или conf_sales_group_office.json)")

                def _norm_code(v):
                    s = self._norm_lookup_value(v).upper()
                    if not s:
                        return ''
                    if re.fullmatch('\\d+', s):
                        return s.lstrip('0').zfill(len(s)) if len(s) > 1 else (s.lstrip('0') or '0')
                    return s

                def _norm_num(v):
                    s = self._norm_lookup_value(v).upper()
                    if not s:
                        return ''
                    if re.fullmatch('\\d+', s):
                        return s.lstrip('0') or '0'
                    return s

                allowed_pairs, ref_source = self._load_allowed_vkgrp_vkbur_pairs(ref_table_name, _norm_num)
                if not allowed_pairs:
                    self._log_skipped_rule(rule, table_name, f'Справочник {ref_table_name} не найден или не дал пар VKGRP+VKBUR (и allowed_combinations в conf не задан).', timestamp)
                    return (0, 0)
                print(f"      [REF] Загружено {len(allowed_pairs)} пар VKGRP+VKBUR из '{ref_source}'")

                vkgrp_col_knvv = self._resolve_column_for_rule(df_to_validate, 'VKGRP', 'KNVV') or matched_column
                vkbur_col_knvv = self._resolve_column_for_rule(df_to_validate, 'VKBUR', 'KNVV')
                if not vkgrp_col_knvv or vkgrp_col_knvv not in df_to_validate.columns:
                    self._log_skipped_rule(rule, table_name, 'Колонка VKGRP не найдена в KNVV', timestamp)
                    return (0, 0)
                if not vkbur_col_knvv or vkbur_col_knvv not in df_to_validate.columns:
                    self._log_skipped_rule(rule, table_name, 'Колонка VKBUR не найдена в KNVV', timestamp)
                    return (0, 0)

                eval_mask = df_to_validate[vkgrp_col_knvv].notna() & (df_to_validate[vkgrp_col_knvv].astype(str).str.strip() != '')
                if not eval_mask.any():
                    self._log_skipped_rule(rule, table_name, 'Нет строк для оценки RCCONF_143.7 после фильтров/NULL VKGRP', timestamp)
                    return (0, 0)

                vkgrp_norm = df_to_validate.loc[eval_mask, vkgrp_col_knvv].apply(_norm_num)
                vkbur_norm = df_to_validate.loc[eval_mask, vkbur_col_knvv].apply(_norm_num)
                pairs = list(zip(vkgrp_norm.tolist(), vkbur_norm.tolist()))
                bad = [i for i, p in enumerate(pairs) if (not p[0]) or (not p[1]) or (p not in allowed_pairs)]
                error_mask = pd.Series(False, index=df_to_validate.index)
                if bad:
                    idx_err = df_to_validate.loc[eval_mask].iloc[bad].index
                    error_mask.loc[idx_err] = True
                error_mask = self._forgive_customer_error_mask(rule_code, df_to_validate, error_mask)
                error_count = int(error_mask.sum())
                total_rows = int(eval_mask.sum())
                error_description = (
                    f"Consistency Between Sales Group and Sales Office: pair (VKGRP, VKBUR) must exist in {ref_source} "
                    f"(is_sales_group_office_allowed='1'). Scope: VTWEG=01, SPART=01; exclude AUFSD in (S,NH,S3,S4,SY,U,R,PR); exclude KDGRP=ZIN."
                )
                error_df = validator._prepare_error_dataframe(df_to_validate, error_mask, 'CONFORMITY', error_description) if error_count > 0 else None
                is_suspicious = self._check_if_suspicious(rule_code, error_count, total_rows)
                if save_result:
                    rule_info = {'rule_code': rule_code, 'rule_description': rule.get('rule_description', 'Unknown rule'), 'quality_category': rule.get('quality_category', 'Unknown'), 'table_name': table_name, 'original_column': column_to_check, 'matched_column': matched_column}
                    total_rows, error_count = self._apply_unique_partner_counts_if_needed(table_name, df_to_validate, error_df, total_rows, error_count)
                    if self._parallel_lock:
                        with self._parallel_lock:
                            self._save_rule_result(rule_info, total_rows, error_count, 0, timestamp, is_suspicious)
                            self._save_rule_error_with_limit(rule_code, table_name, error_df, error_count, is_suspicious, total_rows=total_rows)
                    else:
                        self._save_rule_result(rule_info, total_rows, error_count, 0, timestamp, is_suspicious)
                        self._save_rule_error_with_limit(rule_code, table_name, error_df, error_count, is_suspicious, total_rows=total_rows)
                elif self._parallel_lock:
                    with self._parallel_lock:
                        self._save_rule_error_with_limit(rule_code, table_name, error_df, error_count, is_suspicious, total_rows=total_rows)
                else:
                    self._save_rule_error_with_limit(rule_code, table_name, error_df, error_count, is_suspicious, total_rows=total_rows)
                return (error_count, total_rows)
            if rule_code == 'RCCONF_153.4' and str(table_name or '').strip().upper() == 'KNVV':
                vsbed_col = matched_column if matched_column in df_to_validate.columns else self._resolve_column_for_rule(df_to_validate, 'VSBED', 'KNVV')
                if not vsbed_col or vsbed_col not in df_to_validate.columns:
                    vsbed_col = next((c for c in df_to_validate.columns if str(c).strip().upper() in ('VSBED', 'SDST', 'SHIPCOND', 'SHIPPING_CONDITIONS')), None)
                if not vsbed_col or vsbed_col not in df_to_validate.columns:
                    self._log_skipped_rule(rule, table_name, 'RCCONF_153.4: колонка VSBED не найдена', timestamp)
                    return (0, 0)
                # Нормализация как у SO-кодов: 1 / 1.0 / '01' -> '01'; 5 / '05' -> '05'
                vsbed_norm = self._norm_knvv_so_code_series(df_to_validate[vsbed_col]).str.upper()
                eval_mask = vsbed_norm.ne('')
                if not eval_mask.any():
                    self._log_skipped_rule(rule, table_name, 'RCCONF_153.4: нет заполненных VSBED в scope VTWEG=04/SPART=02', timestamp)
                    return (0, 0)
                # IF VTWEG=04 AND SPART=02 AND VSBED='05' THEN '1' ELSE IF ... VSBED != '05' THEN '0'
                error_mask = eval_mask & (vsbed_norm != '05')
                error_mask = self._forgive_customer_error_mask(rule_code, df_to_validate, error_mask)
                error_count = int(error_mask.sum())
                total_rows = int(eval_mask.sum())
                n_ok = int((eval_mask & (vsbed_norm == '05')).sum())
                top_vsbed = vsbed_norm[eval_mask].value_counts().head(8).to_dict()
                print(f"      [CHECK] RCCONF_153.4: VSBED в scope 04-02 — оценено {total_rows:,}, OK(05)={n_ok:,}, ошибки={error_count:,}; топ VSBED: {top_vsbed}")
                error_description = "VSBED must be '05' when VTWEG='04' and SPART='02' (default '01' is invalid)."
                error_df = validator._prepare_error_dataframe(df_to_validate, error_mask, 'CONFORMITY', error_description) if error_count > 0 else None
                is_suspicious = self._check_if_suspicious(rule_code, error_count, total_rows)
                if save_result:
                    rule_info = {'rule_code': rule_code, 'rule_description': rule.get('rule_description', 'Unknown rule'), 'quality_category': rule.get('quality_category', 'Unknown'), 'table_name': table_name, 'original_column': column_to_check, 'matched_column': vsbed_col}
                    if self._parallel_lock:
                        with self._parallel_lock:
                            self._save_rule_result(rule_info, total_rows, error_count, 0, timestamp, is_suspicious)
                            self._save_rule_error_with_limit(rule_code, table_name, error_df, error_count, is_suspicious, total_rows=total_rows)
                    else:
                        self._save_rule_result(rule_info, total_rows, error_count, 0, timestamp, is_suspicious)
                        self._save_rule_error_with_limit(rule_code, table_name, error_df, error_count, is_suspicious, total_rows=total_rows)
                elif error_df is not None and (not error_df.empty):
                    if self._parallel_lock:
                        with self._parallel_lock:
                            self._save_rule_error_with_limit(rule_code, table_name, error_df, error_count, is_suspicious, total_rows=total_rows)
                    else:
                        self._save_rule_error_with_limit(rule_code, table_name, error_df, error_count, is_suspicious, total_rows=total_rows)
                return (error_count, total_rows)
            if rule_code == 'RCCONF_372.1':
                # Страна ADR2 сверяется с T005 по точному совпадению LAND1, C/R, ISO_Code или INTCA.
                print(f'      [REF] {rule_code}: ADR2.COUNTRY (ISO 3166) vs справочник T005 (LAND1 / C/R / ISO_Code / INTCA)...')
                t005_df = self._get_table_for_rules('T005')
                if t005_df is None or t005_df.empty:
                    print(f'      [WARN] Справочник T005 не найден или пуст для правила {rule_code}')
                    self._log_skipped_rule(rule, table_name, 'RCCONF_372.1: справочник T005 не найден (нужен для ADR2.COUNTRY)', timestamp)
                    return (0, 0)
                country_code_names = ('LAND1', 'C/R', 'ISO_Code', 'INTCA')
                by_upper = {}
                for col in t005_df.columns:
                    key = str(col).strip().upper()
                    if key and key not in by_upper:
                        by_upper[key] = col
                land1_col = None
                for name in country_code_names:
                    if name.upper() in by_upper:
                        land1_col = by_upper[name.upper()]
                        break
                if not land1_col:
                    for ref_candidate in country_code_names:
                        land1_col = self._resolve_column_for_rule(t005_df, ref_candidate, 'T005')
                        if land1_col:
                            break
                if land1_col:
                    print(f'      [REF] T005 — колонка кодов стран: {land1_col}')
                else:
                    print(f'      [WARN] В T005 не найдена колонка кодов стран (LAND1 / C/R / ISO_Code / INTCA). Колонки: {list(t005_df.columns)[:12]}...')
                    self._log_skipped_rule(rule, table_name, 'RCCONF_372.1: в справочнике T005 нет колонки кодов стран (LAND1, C/R, ISO_Code, INTCA) для сравнения с ADR2.COUNTRY', timestamp)
                    return (0, 0)
                valid_countries = set()
                for val in t005_df[land1_col].dropna():
                    val_str = str(val).strip().upper()
                    if val_str:
                        valid_countries.add(val_str)
                print(f'      [REF] Загружено {len(valid_countries)} валидных кодов стран из T005')
                country_col = matched_column
                if country_col not in df_to_validate.columns:
                    for col in df_to_validate.columns:
                        col_lower = col.lower()
                        if col_lower in ['country', 'country_code', 'co', 'cntry'] or 'country' in col_lower:
                            country_col = col
                            print(f'      [REF] Найдена альтернативная колонка COUNTRY: {col}')
                            break
                if country_col not in df_to_validate.columns:
                    print(f'      [WARN] Колонка COUNTRY не найдена в данных для правила {rule_code}')
                    print(f'      [WARN] Искали: {matched_column}, доступные колонки: {list(df_to_validate.columns)[:10]}...')
                    self._log_skipped_rule(rule, table_name, f'Колонка COUNTRY не найдена', timestamp)
                    return (0, 0)
                null_mask = df_to_validate[country_col].isna() | (df_to_validate[country_col].astype(str).str.strip() == '')
                non_null_mask = ~null_mask
                if non_null_mask.any():
                    country_values_upper = df_to_validate.loc[non_null_mask, country_col].astype(str).str.strip().str.upper()
                    error_mask = non_null_mask & ~country_values_upper.isin(valid_countries)
                else:
                    error_mask = pd.Series([False] * len(df_to_validate), index=df_to_validate.index)
                error_mask = self._forgive_customer_error_mask(rule_code, df_to_validate, error_mask)
                error_count = error_mask.sum()
                total_rows = int(non_null_mask.sum())
                error_description = f'Country code in {country_col} not found in reference table T005 (ISO 3166 standard). Valid codes must exist in T005.LAND1.'
                if error_count > 0:
                    error_df = validator._prepare_error_dataframe(df_to_validate, error_mask, 'CONFORMITY', error_description)
                else:
                    error_df = None
                is_suspicious = self._check_if_suspicious(rule_code, error_count, total_rows)
                if save_result:
                    rule_info = {'rule_code': rule_code, 'rule_description': rule.get('rule_description', 'Unknown rule'), 'quality_category': rule.get('quality_category', 'Unknown'), 'table_name': table_name, 'original_column': column_to_check, 'matched_column': matched_column}
                    total_rows, error_count = self._apply_unique_partner_counts_if_needed(table_name, df_to_validate, error_df, total_rows, error_count)
                    if self._parallel_lock:
                        with self._parallel_lock:
                            if error_df is not None and (not error_df.empty):
                                self._save_rule_error_with_limit(rule_code, table_name, error_df, error_count, is_suspicious, total_rows=total_rows)
                            self._save_rule_result(rule_info, total_rows, error_count, 0, timestamp, is_suspicious)
                    else:
                        if error_df is not None and (not error_df.empty):
                            self._save_rule_error_with_limit(rule_code, table_name, error_df, error_count, is_suspicious, total_rows=total_rows)
                        self._save_rule_result(rule_info, total_rows, error_count, 0, timestamp, is_suspicious)
                elif error_df is not None and (not error_df.empty):
                    if self._parallel_lock:
                        with self._parallel_lock:
                            self._save_rule_error_with_limit(rule_code, table_name, error_df, error_count, is_suspicious, total_rows=total_rows)
                    else:
                        self._save_rule_error_with_limit(rule_code, table_name, error_df, error_count, is_suspicious, total_rows=total_rows)
                return (error_count, total_rows)
            if rule_code in self.GEO_COORD_FORMAT_RULES:
                coord_col = matched_column if matched_column in df_to_validate.columns else None
                if coord_col is None:
                    is_long = rule_code == 'RCCONF_383.1'
                    candidates = ['/LOT/GC_LONGITUD', '_LOT_GC_LONGITUD', 'LONGITUDE', 'longitude'] if is_long else ['/LOT/GC_LATITUDE', '_LOT_GC_LATITUDE', 'LATITUDE', 'latitude']
                    for cand in candidates:
                        c = self._find_column_alternative(df_to_validate.columns, cand, table_name)
                        if c and c in df_to_validate.columns:
                            coord_col = c
                            break
                if coord_col is None:
                    self._log_skipped_rule(rule, table_name, f'Для {rule_code} не найдена колонка координаты', timestamp)
                    return (0, 0)
                account_group_col = next((c for c in df_to_validate.columns if str(c).strip().lower() in ('account_group_code', 'b.account_group_code', 'ktokd', 'b.ktokd', 'kna.ktokd', 'kna.ktokd')), None)
                account_group_skip = pd.Series(False, index=df_to_validate.index)
                if account_group_col is not None:
                    account_group_skip = df_to_validate[account_group_col].astype(str).str.strip().str.startswith('7')
                s = df_to_validate[coord_col].astype(str).str.strip()
                null_like = df_to_validate[coord_col].isna() | (s == '') | s.str.lower().isin(['none', 'null', 'nan', 'na'])
                integer_part = s.str.replace(',', '.', regex=False).str.extract('^\\s*([+-]?\\d+)', expand=False).fillna('')
                integer_zero = integer_part.str.lstrip('+-').str.lstrip('0').eq('')
                zero_skip = integer_zero & ~null_like
                skip_mask = null_like | zero_skip | account_group_skip
                evaluated_mask = ~skip_mask
                total_rows = int(evaluated_mask.sum())
                print(f'      [DEBUG] {rule_code}: total={len(df_to_validate):,}, null_like={int(null_like.sum()):,}, to_integer_zero={int(zero_skip.sum()):,}, account_group_7xx={int(account_group_skip.sum()):,}, evaluated={total_rows:,}')
                if total_rows == 0:
                    return (0, 0)
                # Любое число знаков после . или , (не обязательно 6)
                fmt_ok = s.str.match(self.GEO_COORD_FORMAT_RE, na=False)
                error_mask = evaluated_mask & ~fmt_ok
                error_mask = self._forgive_customer_error_mask(rule_code, df_to_validate, error_mask)
                error_count = int(error_mask.sum())
                print(f'      [DEBUG] {rule_code}: coord_col={coord_col}, evaluated={total_rows:,}, errors={error_count:,} (any decimals after .|,)')
                error_description = (
                    f'Invalid coordinate format in {coord_col}. '
                    f'Expected (-)x.y… / (-)xx.y… / (-)xxx.y… with . or , and any number of fractional digits.'
                )
                error_df = validator._prepare_error_dataframe(df_to_validate, error_mask, 'CONFORMITY', error_description) if error_count > 0 else None
                is_suspicious = self._check_if_suspicious(rule_code, error_count, total_rows)
                if save_result:
                    rule_info = {'rule_code': rule_code, 'rule_description': rule.get('rule_description', 'Unknown rule'), 'quality_category': rule.get('quality_category', 'Unknown'), 'table_name': table_name, 'original_column': column_to_check, 'matched_column': coord_col}
                    total_rows, error_count = self._apply_unique_partner_counts_if_needed(table_name, df_to_validate, error_df, total_rows, error_count)
                    if self._parallel_lock:
                        with self._parallel_lock:
                            if error_df is not None and (not error_df.empty):
                                self._save_rule_error_with_limit(rule_code, table_name, error_df, error_count, is_suspicious, total_rows=total_rows)
                            self._save_rule_result(rule_info, total_rows, error_count, 0, timestamp, is_suspicious)
                    else:
                        if error_df is not None and (not error_df.empty):
                            self._save_rule_error_with_limit(rule_code, table_name, error_df, error_count, is_suspicious, total_rows=total_rows)
                        self._save_rule_result(rule_info, total_rows, error_count, 0, timestamp, is_suspicious)
                elif error_df is not None and (not error_df.empty):
                    if self._parallel_lock:
                        with self._parallel_lock:
                            self._save_rule_error_with_limit(rule_code, table_name, error_df, error_count, is_suspicious, total_rows=total_rows)
                    else:
                        self._save_rule_error_with_limit(rule_code, table_name, error_df, error_count, is_suspicious, total_rows=total_rows)
                return (error_count, total_rows)
            if rule_code == 'RCCONF_372.2':
                tel_col = None
                for c in df_to_validate.columns:
                    if str(c).strip().upper() == 'TEL_NUMBER':
                        tel_col = c
                        break
                if tel_col is None:
                    tel_col = self._find_column_alternative(df_to_validate.columns, 'TEL_NUMBER', table_name)
                country_col = None
                for c in df_to_validate.columns:
                    if str(c).strip().upper() in ('COUNTRY', 'COUNTRY_CODE'):
                        country_col = c
                        break
                if country_col is None:
                    country_col = matched_column if matched_column in df_to_validate.columns else None
                if country_col is None:
                    for c in df_to_validate.columns:
                        if 'COUNTRY' in str(c).strip().upper():
                            country_col = c
                            break
                if not tel_col or tel_col not in df_to_validate.columns:
                    self._log_skipped_rule(rule, table_name, 'Для RCCONF_372.2 не найдена колонка TEL_NUMBER', timestamp)
                    return (0, 0)
                if not country_col or country_col not in df_to_validate.columns:
                    self._log_skipped_rule(rule, table_name, 'Для RCCONF_372.2 не найдена колонка COUNTRY', timestamp)
                    return (0, 0)
                tel_s = df_to_validate[tel_col].astype(str).str.strip()
                tel_filled = df_to_validate[tel_col].notna() & (tel_s != '') & ~tel_s.str.lower().isin(['none', 'null', 'nan', 'na'])
                if not tel_filled.any():
                    return (0, 0)
                country_s = df_to_validate[country_col].astype(str).str.strip()
                country_missing = df_to_validate[country_col].isna() | (country_s == '') | country_s.str.lower().isin(['none', 'null', 'nan', 'na'])
                error_mask = tel_filled & country_missing
                error_mask = self._forgive_customer_error_mask(rule_code, df_to_validate, error_mask)
                error_count = int(error_mask.sum())
                total_rows = int(tel_filled.sum())
                error_description = f'{country_col} is required when {tel_col} has a value (ADR2 scope).'
                error_df = validator._prepare_error_dataframe(df_to_validate, error_mask, 'CONFORMITY', error_description) if error_count > 0 else None
                is_suspicious = self._check_if_suspicious(rule_code, error_count, total_rows)
                if save_result:
                    rule_info = {'rule_code': rule_code, 'rule_description': rule.get('rule_description', 'Unknown rule'), 'quality_category': rule.get('quality_category', 'Unknown'), 'table_name': table_name, 'original_column': column_to_check, 'matched_column': country_col}
                    total_rows, error_count = self._apply_unique_partner_counts_if_needed(table_name, df_to_validate, error_df, total_rows, error_count)
                    if self._parallel_lock:
                        with self._parallel_lock:
                            if error_df is not None and (not error_df.empty):
                                self._save_rule_error_with_limit(rule_code, table_name, error_df, error_count, is_suspicious, total_rows=total_rows)
                            self._save_rule_result(rule_info, total_rows, error_count, 0, timestamp, is_suspicious)
                    else:
                        if error_df is not None and (not error_df.empty):
                            self._save_rule_error_with_limit(rule_code, table_name, error_df, error_count, is_suspicious, total_rows=total_rows)
                        self._save_rule_result(rule_info, total_rows, error_count, 0, timestamp, is_suspicious)
                elif error_df is not None and (not error_df.empty):
                    if self._parallel_lock:
                        with self._parallel_lock:
                            self._save_rule_error_with_limit(rule_code, table_name, error_df, error_count, is_suspicious, total_rows=total_rows)
                    else:
                        self._save_rule_error_with_limit(rule_code, table_name, error_df, error_count, is_suspicious, total_rows=total_rows)
                return (error_count, total_rows)
            if rule_code == 'RCCONF_170.7':
                print(f'      [FILTER] Обработка правила {rule_code}: пропускаем записи с пустым Customer Group 4...')
                customer_group_4_col = None
                for col in df_to_validate.columns:
                    col_lower = col.lower()
                    if col_lower == 'kvgr4' or col_lower == 'customer_group_4_code' or 'customer_group_4' in col_lower:
                        customer_group_4_col = col
                        print(f'      [FILTER] Найдена колонка Customer Group 4: {col}')
                        break
                if customer_group_4_col:
                    before_filter = len(df_to_validate)
                    non_null_mask = df_to_validate[customer_group_4_col].notna() & (df_to_validate[customer_group_4_col].astype(str).str.strip() != '') & (df_to_validate[customer_group_4_col].astype(str).str.strip() != '-1') & (df_to_validate[customer_group_4_col].astype(str).str.strip().str.lower() != 'null')
                    df_to_validate = df_to_validate[non_null_mask].copy()
                    filtered_count = before_filter - len(df_to_validate)
                    if filtered_count > 0:
                        print(f'      [FILTER] Пропущено записей с пустым Customer Group 4: {filtered_count} (осталось {len(df_to_validate)} для проверки)')
                    if df_to_validate.empty:
                        print(f'      [INFO] После фильтрации все записи пропущены (Customer Group 4 пустое)')
                        self._log_skipped_rule(rule, table_name, 'Все записи имеют пустое Customer Group 4', timestamp)
                        return (0, 0)
                else:
                    print(f'      [WARN] Колонка Customer Group 4 (KVGR4) не найдена для правила {rule_code}')
            if rule_code in ['RCCONF_38.3', 'RCCONF_38.5', 'RCCONF_39.3', 'RCCONF_39.3.2', 'RCCONF_39.5', 'RCCONF_39.5.2']:
                params['technical_definition'] = technical_def
                params['rule_code'] = rule_code
            elif rule_code in ['RCCONF_18.2', 'RCCONF_22.2']:
                params['rule_code'] = rule_code
                params['technical_definition'] = technical_def
            else:
                params['rule_code'] = rule_code
            if table_name == 'BUT000' and isinstance(validator, (CrossColumnEqualityValidator, CrossColumnEqualityCheckValidator)):
                second_col = params.get('second_column', 'НЕ НАЙДЕНА')
                print(f"      [DEBUG] Правило {rule_code}: сравниваем '{matched_column}' с '{second_col}'")
                if second_col in df_to_validate.columns:
                    sample_vals1 = df_to_validate[matched_column].head(3).tolist() if matched_column in df_to_validate.columns else []
                    sample_vals2 = df_to_validate[second_col].head(3).tolist()
                    print(f'      [DEBUG] Примеры значений: {matched_column}={sample_vals1}, {second_col}={sample_vals2}')
            if self.debug and rule_code in ['RCCONF_39.5', 'RCCONF_39.5.2']:
                print(f'      [DEBUG] Вызов validator.validate() для {rule_code}: строк={len(df_to_validate):,}, колонка={matched_column}')
            if rule_code == 'RCCONF_119.2' and isinstance(validator, PaymentTermsConsistencyValidator):
                knb1_kunnr_col = self._find_kunnr_column(df_to_validate) or next((c for c in df_to_validate.columns if str(c).strip().upper() == 'KUNNR'), None)
                knvv_df = self.memory_manager.get_table('KNVV')
                knvv_kunnr_col = None
                knvv_zterm_col = None
                if knvv_df is not None and (not knvv_df.empty):
                    knvv_kunnr_col = next((c for c in knvv_df.columns if str(c).strip().upper() == 'KUNNR'), None) or self._find_kunnr_column(knvv_df)
                    knvv_zterm_col = next((c for c in knvv_df.columns if str(c).strip().upper() == 'ZTERM'), None) or self._find_column_alternative(knvv_df.columns, 'ZTERM', 'KNVV')
                params.update({'knb1_kunnr_col': knb1_kunnr_col, 'db_path': getattr(self, 'db_path', None), 'knvv_df': knvv_df, 'knvv_kunnr_col': knvv_kunnr_col, 'knvv_zterm_col': knvv_zterm_col})
            if is_recon_1131 and isinstance(validator, ReconAccountConsistencyValidator):
                account_group_col = None
                for c in df_to_validate.columns:
                    cu = str(c).strip().lower()
                    if cu in ('account_group_code', 'b.account_group_code', 'ktokd', 'b.ktokd'):
                        account_group_col = c
                        break
                if not account_group_col:
                    account_group_col = self._find_column_alternative(df_to_validate.columns, 'account_group_code', table_name)
                recon_ref_path = os.path.join(parent_dir, 'json files', 'conf_recon_accounts.json')
                if not os.path.isfile(recon_ref_path):
                    self._log_skipped_rule(rule, table_name, f'RCCONF_113.1: не найден {recon_ref_path}', timestamp)
                    return (0, 0)
                params.update({'account_group_col': account_group_col, 'reference_path': recon_ref_path})
                print(f'      [DEBUG] RCCONF_113.1: recon_col={matched_column}, account_group_col={account_group_col}, ref={recon_ref_path}')
            if rule_code == 'RCCONF_115.11':
                matrix_rules, matrix_path = self._load_planning_group_matrix()
                if not matrix_rules:
                    self._log_skipped_rule(rule, table_name, 'conf_planning_group_matrix.json не найден или пуст', timestamp)
                    return (0, 0)
                account_group_col = next((c for c in df_to_validate.columns if str(c).strip() in ('kna.KTOKD', 'kna.ktokd')), None) or next((c for c in df_to_validate.columns if str(c).strip().lower() in ('account_group_code', 'b.account_group_code', 'ktokd', 'b.ktokd')), None) or self._find_column_alternative(df_to_validate.columns, 'account_group_code', table_name)
                zterm_col = next((c for c in df_to_validate.columns if str(c).strip().upper() == 'ZTERM'), None) or self._find_column_alternative(df_to_validate.columns, 'ZTERM', table_name)
                if not account_group_col:
                    self._log_skipped_rule(rule, table_name, 'Для RCCONF_115.11 не найден account_group_code (KTOKD из KNA1 после JOIN)', timestamp)
                    return (0, 0)
                if not zterm_col:
                    self._log_skipped_rule(rule, table_name, 'Для RCCONF_115.11 не найдена колонка ZTERM', timestamp)
                    return (0, 0)
                print(f'      [DEBUG] RCCONF_115.11: fdgrv_col={matched_column}, account_group_col={account_group_col} (KNA1.KTOKD), zterm_col={zterm_col}, matrix={matrix_path}')
                print("      [DEBUG] RCCONF_115.11 logic: compare ZTERM + FDGRV only; '*' in ZTERM is wildcard")
                term_to_planning = {}
                for item in matrix_rules:
                    if not isinstance(item, dict):
                        continue
                    t = self._norm_lookup_value(item.get('terms_of_payment_code')).upper()
                    p = self._norm_lookup_value(item.get('planning_group_code')).upper()
                    if not p:
                        continue
                    if not t:
                        t = '*'
                    term_to_planning.setdefault(t, set()).add(p)
                if not term_to_planning:
                    self._log_skipped_rule(rule, table_name, 'RCCONF_115.11: conf_planning_group_matrix не содержит валидных строк rules[]', timestamp)
                    return (0, 0)
                fdgrv_norm = df_to_validate[matched_column].apply(self._norm_lookup_value)
                account_group_norm = df_to_validate[account_group_col].apply(self._norm_lookup_value)
                zterm_norm = df_to_validate[zterm_col].apply(self._norm_lookup_value)
                skip_mask = (fdgrv_norm == '') | account_group_norm.str.startswith('7') | account_group_norm.isin({'9096', '9022', '9023', '9095'})
                evaluated_mask = ~skip_mask
                total_rows = int(evaluated_mask.sum())
                if total_rows == 0:
                    self._log_skipped_rule(rule, table_name, 'Нет записей для оценки RCCONF_115.11 после skip-условий', timestamp)
                    return (0, 0)
                fdgrv_upper = fdgrv_norm.str.upper()
                zterm_upper = zterm_norm.str.upper()
                allowed_series = pd.Series([set()] * len(df_to_validate), index=df_to_validate.index, dtype=object)
                for idx in df_to_validate.index[evaluated_mask]:
                    t = zterm_upper.loc[idx] if zterm_upper.loc[idx] else '*'
                    allowed = set()
                    allowed |= term_to_planning.get(t, set())
                    allowed |= term_to_planning.get('*', set())
                    allowed_series.loc[idx] = allowed
                error_mask = evaluated_mask & ~df_to_validate.index.to_series().apply(lambda i: fdgrv_upper.loc[i] in (allowed_series.loc[i] or set()))
                error_mask = self._forgive_customer_error_mask(rule_code, df_to_validate, error_mask)
                error_count = int(error_mask.sum())
                error_description = "Invalid value in column FDGRV: planning_group_code not found in conf_planning_group_matrix for terms_of_payment_code (ZTERM) with wildcard '*'. Skip if FDGRV empty or KNA1 account_group_code (KTOKD) starts with 7 or IN (9096,9022,9023,9095)."
                error_df = validator._prepare_error_dataframe(df_to_validate, error_mask, 'CONFORMITY', error_description) if error_count > 0 else None
                if error_df is not None and (not error_df.empty):
                    error_df['FDGRV_ACTUAL'] = fdgrv_norm.loc[error_df.index].values
                    error_df['LOOKUP_ACCOUNT_GROUP_KTOKD'] = account_group_norm.loc[error_df.index].values
                    error_df['LOOKUP_TERMS_OF_PAYMENT'] = zterm_norm.loc[error_df.index].values
                    error_df['ALLOWED_PLANNING_GROUPS'] = error_df.index.to_series().apply(lambda i: ', '.join(sorted(list(allowed_series.loc[i] or set())))[:2000]).values
                    error_df['DQ_RULE_CHECK_COLUMNS'] = f"KNB1 planning_group_code [{matched_column}] (FDGRV) сверяется с conf_planning_group_matrix по terms_of_payment_code [{zterm_col}] (ZTERM) с wildcard '*'; фильтр по KNA1 account_group_code [{account_group_col}] (не «7…», не 9096/9022/9023/9095); пустой FDGRV — не оценивается"
                    error_df['DQ_ERROR_DESCRIPTION'] = error_df.apply(lambda row: f"FDGRV='{row['FDGRV_ACTUAL']}' не найден в матрице для ZTERM='{row['LOOKUP_TERMS_OF_PAYMENT']}' (допустимо: {row['ALLOWED_PLANNING_GROUPS']}). KTOKD='{row['LOOKUP_ACCOUNT_GROUP_KTOKD']}'", axis=1)
                    empty_fdgrv_mask = error_df['FDGRV_ACTUAL'].apply(lambda v: self._norm_lookup_value(v) == '')
                    if empty_fdgrv_mask.any():
                        before_cnt = len(error_df)
                        error_df = error_df[~empty_fdgrv_mask].copy()
                        error_count = len(error_df)
                        print(f'      [FILTER] RCCONF_115.11: исключены строки с пустым FDGRV из error_df: {before_cnt} -> {error_count}')
                    if error_df.empty:
                        error_df = None
                        error_count = 0
                is_suspicious = self._check_if_suspicious(rule_code, error_count, total_rows)
                if save_result:
                    rule_info = {'rule_code': rule_code, 'rule_description': rule.get('rule_description', 'Unknown rule'), 'quality_category': rule.get('quality_category', 'Unknown'), 'table_name': table_name, 'original_column': column_to_check, 'matched_column': matched_column}
                    total_rows, error_count = self._apply_unique_partner_counts_if_needed(table_name, df_to_validate, error_df, total_rows, error_count)
                    if self._parallel_lock:
                        with self._parallel_lock:
                            self._save_rule_result(rule_info, total_rows, error_count, 0, timestamp, is_suspicious)
                            if error_df is not None and (not error_df.empty):
                                self._save_rule_error_with_limit(rule_code, table_name, error_df, error_count, is_suspicious, total_rows=total_rows)
                    else:
                        self._save_rule_result(rule_info, total_rows, error_count, 0, timestamp, is_suspicious)
                        if error_df is not None and (not error_df.empty):
                            self._save_rule_error_with_limit(rule_code, table_name, error_df, error_count, is_suspicious, total_rows=total_rows)
                elif error_df is not None and (not error_df.empty):
                    if self._parallel_lock:
                        with self._parallel_lock:
                            self._save_rule_error_with_limit(rule_code, table_name, error_df, error_count, is_suspicious, total_rows=total_rows)
                    else:
                        self._save_rule_error_with_limit(rule_code, table_name, error_df, error_count, is_suspicious, total_rows=total_rows)
                return (error_count, total_rows)
            if rule_code == 'RCCONF_15.1' and str(table_name or '').strip().upper() == 'BUT000':
                org3_res = self._find_column_alternative(df_to_validate.columns, 'NAME_ORG3', table_name)
                if org3_res:
                    params['org3_column_resolved'] = org3_res
            if rule_code == 'RCCONF_12.4' and str(table_name or '').strip().upper() == 'BUT000':
                country_col = self._resolve_column_for_rule(df_to_validate, 'C/R', table_name)
                if not country_col:
                    for c in df_to_validate.columns:
                        if str(c).strip().upper() in ('C/R', 'CR', 'COUNTRY', 'LAND1', 'COUNTRY_CODE'):
                            country_col = c
                            break
                if country_col and country_col in df_to_validate.columns:
                    params['country_column'] = country_col
                    params['excluded_countries'] = ['AM', 'BY', 'CZ', 'SK']
                    print(f"      [FILTER] RCCONF_12.4: исключены страны AM/BY/CZ/SK по колонке '{country_col}'")
            if rule_code == 'RCCONF_22.3' and str(table_name or '').strip().upper() == 'ADRC':
                country_col = self._resolve_column_for_rule(df_to_validate, 'COUNTRY', table_name)
                if not country_col:
                    country_col = self._resolve_column_for_rule(df_to_validate, 'C/R', table_name)
                if not country_col:
                    for c in df_to_validate.columns:
                        if str(c).strip().upper() in ('C/R', 'CR', 'COUNTRY', 'LAND1', 'COUNTRY_CODE'):
                            country_col = c
                            break
                if country_col and country_col in df_to_validate.columns:
                    params['country_column'] = country_col
                    params['excluded_countries'] = ['AM', 'BY', 'CZ', 'SK']
                    print(f"      [FILTER] RCCONF_22.3: исключены страны AM/BY/CZ/SK по колонке '{country_col}'")
            if rule_code == 'RCCONF_21.1' and str(table_name or '').strip().upper() == 'ADRC':
                country_col = self._resolve_column_for_rule(df_to_validate, 'COUNTRY', table_name)
                if not country_col:
                    for cand in ('C/R', 'C_R', 'PO_C/R', 'LAND1'):
                        country_col = self._resolve_column_for_rule(df_to_validate, cand, table_name)
                        if country_col:
                            break
                if not country_col:
                    for c in df_to_validate.columns:
                        if str(c).strip().upper() in ('C/R', 'C_R', 'PO_C/R', 'COUNTRY', 'LAND1'):
                            country_col = c
                            break
                if country_col and country_col in df_to_validate.columns:
                    params['country_column'] = country_col
                t005_df = self._get_table_for_rules('T005')
                t005_by_country = {}
                if t005_df is not None and (not t005_df.empty):
                    land_col = next((c for c in t005_df.columns if str(c).strip().upper() in ('LAND1', 'C/R', 'COUNTRY')), None)
                    if land_col:
                        for _, row in t005_df.iterrows():
                            cc = str(row.get(land_col, '')).strip().upper()
                            if cc:
                                t005_by_country[cc] = row.to_dict()
                params['t005_by_country'] = t005_by_country
                print(f'      [REF] RCCONF_21.1: T005 country rules loaded: {len(t005_by_country)}')
            if rule_code == 'RCCOMP_375.1.2':
                adr6_df = self._get_adr6_df()
                if adr6_df is not None and (not adr6_df.empty):
                    params['adr6_df'] = adr6_df
                    print(f'      [ADR6] RCCOMP_375.1.2: подключена таблица ADR6 ({len(adr6_df):,} строк) для проверки e-mail')
                else:
                    print('      [WARN] RCCOMP_375.1.2: таблица ADR6 не найдена — проверяется только TEL_NUMBER')
            if rule_code in ('RCCONF_383.3', 'RCCONF_384.3'):
                from utils.ru_geo_bounds import pick_coord_column
                want_axis = 'lon' if rule_code == 'RCCONF_383.3' else 'lat'
                picked = pick_coord_column(df_to_validate.columns, want_axis)
                if not picked:
                    label = 'долгота' if want_axis == 'lon' else 'широта'
                    self._log_skipped_rule(rule, table_name, f'{rule_code}: колонка {label} не найдена', timestamp)
                    return (0, 0)
                if picked != matched_column:
                    print(f"      [COL] {rule_code}: только {('долгота' if want_axis == 'lon' else 'широта')} '{picked}'")
                matched_column = picked
                rule_info['matched_column'] = picked
                if getattr(validator, 'rule_info', None) is not None:
                    validator.rule_info['matched_column'] = picked
                df_to_validate, geo_skip = self._filter_geo_rule_knvv_scope(df_to_validate, rule_code)
                if geo_skip:
                    self._log_skipped_rule(rule, table_name, geo_skip, timestamp)
                    return (0, 0)
                if df_to_validate.empty:
                    self._log_skipped_rule(rule, table_name, f'{rule_code}: нет клиентов KNVV VTWEG/SPART 01/01 вне 04/01 и 04/02', timestamp)
                    return (0, 0)
            total_rows, error_count, error_df = validator.validate(df_to_validate, matched_column, **params)
            if taxnum_baseline_total is not None:
                total_rows = taxnum_baseline_total
            if is_recon_1131 and total_rows == 0 and (error_count == 0):
                st = getattr(self, '_last_kna1_join_stats', {}) or {}
                ag_col = params.get('account_group_col') or self._find_account_group_column(df_to_validate)
                skip_reason = f'RCCONF_113.1: нет строк для оценки (нужны заполненные AKONT и KTOKD из KNA1). Строк KNB1 в срезе: {len(df_to_validate):,}'
                if ag_col and ag_col in df_to_validate.columns:
                    from utils.sap_account_keys import norm_sap_account_group, norm_sap_recon_account
                    has_k = df_to_validate[ag_col].apply(norm_sap_account_group) != ''
                    has_a = df_to_validate[matched_column].apply(norm_sap_recon_account) != ''
                    skip_reason += f'; с KTOKD: {int(has_k.sum()):,}; с AKONT: {int(has_a.sum()):,}; с обоими: {int((has_k & has_a).sum()):,}'
                self._log_skipped_rule(rule, table_name, skip_reason, timestamp)
                return (0, 0)
            if rule_code == 'RCCONF_38.3' and error_df is not None and (not error_df.empty):
                r3_user_col = None
                for col in error_df.columns:
                    col_lower = col.lower()
                    if col_lower == 'r3_user' or col_lower == 'r3user' or 'r3_user' in col_lower or ('r3user' in col_lower):
                        r3_user_col = col
                        break
                if r3_user_col:
                    before_count = len(error_df)
                    error_df = error_df[error_df[r3_user_col].astype(str).str.strip() == '1'].copy()
                    after_count = len(error_df)
                    if before_count != after_count:
                        print(f"      [FILTER] Дополнительная фильтрация error_df: {before_count} → {after_count} записей (только R3_USER='1')")
                        error_count = after_count
                else:
                    print(f'      [WARN] Колонка R3_USER не найдена в error_df для правила {rule_code}')
                    for col in df.columns:
                        col_lower = col.lower()
                        if col_lower == 'r3_user' or col_lower == 'r3user' or 'r3_user' in col_lower or ('r3user' in col_lower):
                            if error_df.index.isin(df.index).any():
                                original_mask = df[col].astype(str).str.strip() == '1'
                                error_df = error_df[error_df.index.isin(df[original_mask].index)].copy()
                                error_count = len(error_df)
                                print(f'      [FILTER] Отфильтровано error_df по индексам исходного DataFrame: {len(error_df)} записей')
                            break
            error_df, error_count = self._forgive_customer_error_frame(rule_code, error_df, error_count)
            error_df, error_count = self._forgive_adr2_local_segment_phone(rule_code, table_name, error_df, error_count)
            if error_df is not None and (not error_df.empty):
                if len(error_df) > total_rows:
                    print(f'      [ERROR] Валидатор вернул error_df с {len(error_df)} строками, но total_rows={total_rows}')
                    error_df = pd.DataFrame()
                    error_count = 0
                elif len(error_df) > error_count * 1.1:
                    print(f'      [WARN] error_df содержит {len(error_df)} строк, но error_count={error_count}')
                    error_df = error_df.head(error_count)
            total_rows, error_count = self._apply_unique_partner_counts_if_needed(table_name, df_to_validate, error_df, total_rows, error_count)
            is_suspicious = self._check_if_suspicious(rule_code, error_count, total_rows)
            filtered_adr2_addr_partner_df = None
            if self._parallel_lock:
                with self._parallel_lock:
                    if error_df is not None and (not error_df.empty):
                        self._save_rule_error_with_limit(rule_code, table_name, error_df, error_count, is_suspicious, total_rows)
                    if save_result:
                        self._save_rule_result(rule_info, total_rows, error_count, 0, timestamp, is_suspicious, filtered_adr2_addr_partner_df=filtered_adr2_addr_partner_df)
            else:
                if error_df is not None and (not error_df.empty):
                    self._save_rule_error_with_limit(rule_code, table_name, error_df, error_count, is_suspicious, total_rows)
                if save_result:
                    self._save_rule_result(rule_info, total_rows, error_count, 0, timestamp, is_suspicious, filtered_adr2_addr_partner_df=filtered_adr2_addr_partner_df)
            return (error_count, total_rows)
        except Exception as e:
            self._last_rule_error = str(e)
            print(f'      [ERROR] {rule_code} ({table_name}): {type(e).__name__}: {e}')
            if save_result:
                self._log_failed_rule(rule, table_name, str(e), timestamp)
            return (0, 0)

    def _forgive_customer_error_mask(self, rule_code, df, error_mask):
        if not str(rule_code or '').upper().startswith('RC'):
            return error_mask
        if df is None or error_mask is None:
            return error_mask
        try:
            from utils.rule_exceptions import clear_errors_for_exceptions
            return clear_errors_for_exceptions(df, rule_code, error_mask)
        except Exception as exc:
            print(f'      [WARN] customer partner exceptions: {exc}')
            return error_mask

    def _forgive_customer_error_frame(self, rule_code, error_df, error_count):
        count = int(error_count or 0)
        if not str(rule_code or '').upper().startswith('RC'):
            return error_df, count
        try:
            from utils.rule_exceptions import drop_forgiven_error_rows, find_partner_column, _norm_partner
            new_df, dropped = drop_forgiven_error_rows(rule_code, error_df)
        except Exception as exc:
            print(f'      [WARN] customer partner exceptions: {exc}')
            return error_df, count
        if not dropped:
            return error_df, count
        if new_df is None or getattr(new_df, 'empty', True):
            return (new_df if new_df is not None else pd.DataFrame()), 0
        old_len = 0 if error_df is None else len(error_df)
        if count == old_len:
            return new_df, len(new_df)
        col = find_partner_column(new_df.columns)
        if col:
            keys = new_df[col].map(_norm_partner)
            keys = keys[keys != '']
            return new_df, int(keys.nunique())
        return new_df, max(0, count - dropped)

    def _ausp_value_is_seasonal_3(self, value) -> bool:
        if value is None or (isinstance(value, float) and pd.isna(value)):
            return False
        text = str(value).strip()
        if not text or text.lower() in {'nan', 'none', 'null', 'na', '<na>'}:
            return False
        if text.endswith('.0') and text[:-2].replace('-', '').isdigit():
            text = text[:-2]
        compact = re.sub(r'[^A-Z0-9]', '', text.upper())
        return compact in {'3', 'SEASONAL'}

    def _resolve_link_guid_column(self, df):
        if df is None or getattr(df, 'empty', True):
            return None
        named = []
        for col in df.columns:
            compact = re.sub(r'[^A-Z0-9]', '', str(col).upper())
            if compact == 'GUID':
                return col
            if compact in {'PARTNERGUID', 'ADDRESSGUID', 'ADDRGUID'}:
                named.append(col)
        if named:
            return named[0]
        return next((col for col in df.columns if str(col).strip().upper() == 'OBJEK'), None)

    def _seasonal_phone_ausp_frame(self):
        for name in ('AUSP_577', 'AUSP577'):
            self.memory_manager.ensure_table_loaded(name, reload_if_empty=True)
            frame = self.memory_manager.get_table(name)
            if frame is not None and not getattr(frame, 'empty', True):
                return frame, name, True
        ausp = self.memory_manager.get_table('AUSP')
        if ausp is None or getattr(ausp, 'empty', True):
            self.memory_manager.ensure_table_loaded('AUSP', reload_if_empty=True)
            ausp = self.memory_manager.get_table('AUSP')
        return ausp, 'AUSP', False

    def _local_segment_phone_addr_keys(self):
        cached = getattr(self, '_local_segment_phone_addr_key_cache', None)
        if cached is not None:
            return cached
        keys = set()
        self._local_segment_phone_addr_key_cache = keys
        try:
            ausp, source_name, dedicated = self._seasonal_phone_ausp_frame()
            but020 = self._get_but020_table_for_join()
            if ausp is None or getattr(ausp, 'empty', True) or but020 is None or getattr(but020, 'empty', True):
                print('      [WARN] AUSP 577: нет таблицы AUSP_577/AUSP или BUT020, телефон Seasonal=3 не снимается')
                return keys
            atinn_col, atwrt_col = self._find_ausp_columns(ausp.columns, 'AUSP_577')
            guid_ausp = self._resolve_link_guid_column(ausp)
            guid_but = self._resolve_link_guid_column(but020)
            addr_but, _partner_but = self._resolve_but020_join_columns(but020)
            value_cols = []
            if atwrt_col:
                value_cols.append(atwrt_col)
            for col in ausp.columns:
                compact = re.sub(r'[^A-Z0-9]', '', str(col).upper())
                if compact in {'ATWTB', 'ATBEZ', 'ATWTBTEXT'} and col not in value_cols:
                    value_cols.append(col)
            if not value_cols or not guid_ausp or not guid_but or not addr_but or (not atinn_col and not dedicated):
                print(
                    f'      [WARN] AUSP 577: не хватает колонок '
                    f'{source_name} ATINN/ATWRT/GUID={atinn_col}/{atwrt_col}/{guid_ausp}, '
                    f'BUT020 GUID/ADRNR={guid_but}/{addr_but}'
                )
                return keys
            if atinn_col:
                atinn = ausp[atinn_col].map(self.memory_manager._normalize_atinn_value)
                scope = ausp.loc[atinn.eq('577')]
            else:
                scope = ausp
            if scope.empty:
                print(f'      [INFO] AUSP 577: в {source_name} нет строк ATINN 577')
                return keys
            value_hit = pd.Series(False, index=scope.index)
            for col in value_cols:
                value_hit = value_hit | scope[col].map(self._ausp_value_is_seasonal_3)
            scope = scope.loc[value_hit]
            if scope.empty:
                print(f'      [INFO] AUSP 577: в {source_name} нет Seasonal=3')
                return keys
            guids = {
                self._norm_partner_guid_key(value)
                for value in scope[guid_ausp].tolist()
            }
            guids.discard('')
            but_guid = but020[guid_but].map(self._norm_partner_guid_key)
            linked = but020.loc[but_guid.isin(guids)]
            if linked.empty:
                print(f'      [INFO] AUSP 577: GUID {len(guids):,} не нашлись в BUT020')
                return keys
            digits = self._addr_digits_series(linked[addr_but])
            for variant in self._addr_key_variants_series(digits):
                keys.update(value for value in variant.tolist() if value)
            print(
                f'      [INFO] AUSP 577 Seasonal=3: '
                f'источник {source_name}, GUID {len(guids):,}, адресов BUT020 {len(keys):,}'
            )
        except Exception as exc:
            print(f'      [WARN] AUSP 577 Seasonal=3: {exc}')
        return keys

    def _forgive_adr2_local_segment_phone(self, rule_code, table_name, error_df, error_count):
        code = str(rule_code or '').strip().upper()
        count = int(error_count or 0)
        if code not in self.ADR2_SEASONAL_MISSING_PHONE_RULES or str(table_name or '').strip().upper() != 'ADR2':
            return error_df, count
        if error_df is None or getattr(error_df, 'empty', True):
            return error_df, count
        keys = self._local_segment_phone_addr_keys()
        if not keys:
            return error_df, count
        addr_col = self._resolve_addrnumber_column(error_df, 'ADR2')
        if not addr_col or addr_col not in error_df.columns:
            print(f'      [WARN] {code}: в ошибках нет ADRNR, AUSP 577 не применён')
            return error_df, count
        digits = self._addr_digits_series(error_df[addr_col])
        hit = pd.Series(False, index=error_df.index)
        for variant in self._addr_key_variants_series(digits):
            hit = hit | variant.isin(keys)
        removed = int(hit.sum())
        if not removed:
            return error_df, count
        kept = error_df.loc[~hit].copy()
        print(
            f'      [EXCEPT] {code}: AUSP 577 Seasonal=3, '
            f'снято {removed:,} строк без телефона'
        )
        if kept.empty:
            return kept, 0
        if count == len(error_df):
            return kept, len(kept)
        return kept, max(0, count - removed)

    def _promote_lookup_columns_in_error_df(self, error_df):
        """LOOKUP_* / DQ_* — в начало Excel ошибок (удобно читать рядом со STAT)."""
        if error_df is None or error_df.empty:
            return error_df
        prefer = [
            'DQ_RULE_CODE',
            'DQ_ERROR_DESCRIPTION',
            'DQ_RULE_CHECK_COLUMNS',
            'LOOKUP_MATERIAL_DESCRIPTION',
            'LOOKUP_MATERIAL_TYPE',
            'LOOKUP_MATERIAL_GROUP',
            'LOOKUP_JEST_STAT',
            'LOOKUP_EQUIPMENT_STATUS',
            'LOOKUP_ORDER_BLOCK',
            'LOOKUP_ACCOUNT_GROUP',
            'LOOKUP_CDE_TYPE',
            'LOOKUP_EQUIPMENT_MODEL',
            'LOOKUP_KUNDE',
            'LOOKUP_CDE_CATEGORY',
            'LOOKUP_NUMBER_OF_DOORS',
            'LOOKUP_ALLOWED_DOOR_EQ',
            'STAT',
            'OBJNR',
            'EQUNR',
            'INACT',
            'equipment_status_code',
            'cde_type',
            'equipment_model',
            'KUNDE',
            'central_order_block_code',
            'AUFSD',
            'KTOKD',
        ]
        checked = []
        for key in ('DQ_COLUMN_CHECKED', 'DQ_COLUMN_CHECKED_1', 'DQ_COLUMN_CHECKED_2'):
            if key not in error_df.columns:
                continue
            raw = error_df[key].dropna().astype(str).str.strip()
            raw = raw[raw.ne('') & ~raw.str.startswith('[!]')]
            if raw.empty:
                continue
            for part in str(raw.iloc[0]).split(','):
                name = part.strip()
                if name and name in error_df.columns and name not in checked and name not in prefer:
                    checked.append(name)
        prefer = prefer + checked
        front = [c for c in prefer if c in error_df.columns]
        rest = [c for c in error_df.columns if c not in front]
        # остальные LOOKUP_/DQ_ сразу после prefer
        extra_lu = [c for c in rest if str(c).startswith('LOOKUP_') or str(c).startswith('DQ_')]
        rest2 = [c for c in rest if c not in extra_lu]
        return error_df[front + extra_lu + rest2].copy()

    def _shrink_material_result_for_duplicate_errors(self, rule_code, table_name, removed):
        if self.load_profile != 'material' or not removed:
            return
        code = str(rule_code or '').strip().upper()
        table = str(table_name or '').strip().upper()
        with self._results_lock:
            for existing in self.results:
                if str(existing.get('rule_code') or '').strip().upper() != code:
                    continue
                if str(existing.get('table_name') or '').strip().upper() != table:
                    continue
                failed = max(0, int(existing.get('failed') or 0) - int(removed))
                total = max(failed, int(existing.get('total_records') or 0) - int(removed))
                passed = total - failed
                rate = round(passed / total * 100, 2) if total else 0
                suspicious = self._check_if_suspicious(rule_code, failed, total)
                if total == 0:
                    status, color = ('ОШИБКА ВЫПОЛНЕНИЯ', 'red')
                elif failed == 0:
                    status, color = ('УСПЕШНО', 'green')
                elif suspicious:
                    status = 'МАССОВЫЕ ОШИБКИ' if failed > self.MAX_ERRORS_TO_SAVE else 'ПОДОЗРИТЕЛЬНО'
                    color = 'orange'
                else:
                    status, color = ('ОШИБКИ', 'red')
                old = str(existing.get('comments') or '')
                marker = 'В итоговом скоупе'
                scope = old[old.index(marker):].strip() if marker in old else ''
                comments = ''
                if suspicious and total > 0:
                    comments = f'ПОДОЗРИТЕЛЬНО: {failed / total * 100:.1f}% ДАННЫХ С ОШИБКАМИ - ПРОВЕРИТЬ ЛОГИКУ ПРАВИЛА'
                if scope:
                    comments = f'{comments} {scope}'.strip() if comments else scope
                existing['failed'] = failed
                existing['passed'] = passed
                existing['total_records'] = total
                existing['total_evaluated'] = total
                existing['success_rate_%'] = rate
                existing['status'] = status
                existing['status_color'] = color
                existing['comments'] = comments
                return

    def _drop_material_duplicate_error_rows(self, rule_code, table_name, error_df, error_count, total_rows, is_suspicious):
        if self.load_profile != 'material' or error_df is None or error_df.empty:
            return error_df, error_count, total_rows, is_suspicious
        before = len(error_df)
        error_df = error_df.drop_duplicates()
        removed = before - len(error_df)
        if not removed:
            return error_df, error_count, total_rows, is_suspicious
        print(
            f'      [INFO] {rule_code} ({table_name}): из ошибочных строк убрано полных дубликатов {removed:,} (осталось {len(error_df):,})',
            flush=True,
        )
        error_count = len(error_df)
        total_rows = max(int(error_count), int(total_rows) - removed)
        is_suspicious = self._check_if_suspicious(rule_code, error_count, total_rows)
        self._shrink_material_result_for_duplicate_errors(rule_code, table_name, removed)
        return error_df, error_count, total_rows, is_suspicious

    def _save_rule_error_with_limit(self, rule_code, table_name, error_df, error_count, is_suspicious, total_rows):
        """Сохраняет строки с ошибками. Для ADR2 лимит на число строк снят."""
        if error_df is None or error_df.empty:
            return
        if 'DQ_TIMESTAMP' in error_df.columns:
            error_df = error_df.drop(columns=['DQ_TIMESTAMP'])
        error_df = self._attach_material_description_to_error_df(error_df)
        try:
            error_df = self._promote_lookup_columns_in_error_df(error_df)
        except Exception:
            pass
        try:
            from utils.column_map_resolver import drop_export_alias_duplicates
            before = list(error_df.columns)
            error_df = drop_export_alias_duplicates(error_df, table_name, self.column_map, parent_dir)
            dropped = [c for c in before if c not in error_df.columns]
            if dropped:
                print(f'      [MAP] {rule_code}: из ошибок убраны алиасы (SAP уже есть): {", ".join(dropped[:8])}' + (f' и ещё {len(dropped) - 8}' if len(dropped) > 8 else ''))
        except Exception as e:
            print(f'      [WARN] {rule_code}: не удалось убрать alias-колонки: {e}')
        if self._normalize_rule_code(rule_code) == 'RCCOMP_113.1' and 'AKONT' not in error_df.columns:
            src_col = None
            if 'DQ_COLUMN_CHECKED' in error_df.columns:
                try:
                    cn = str(error_df['DQ_COLUMN_CHECKED'].iloc[0]).strip()
                    if cn and cn in error_df.columns:
                        src_col = cn
                except Exception:
                    src_col = None
            if src_col is None:
                src_col = self._find_column_alternative(error_df.columns, 'AKONT', table_name)
            if src_col and src_col in error_df.columns:
                error_df = error_df.copy()
                error_df['AKONT'] = error_df[src_col]
            else:
                error_df = error_df.copy()
                error_df['AKONT'] = ''
        if self._normalize_rule_code(rule_code) in self.RULES_ERROR_EXPORT_KNA1_KTOKD:
            error_df = self._enrich_error_df_kna1_ktokd(error_df, table_name, rule_code)
        if str(table_name or '').strip().upper() == 'ADRC':
            name1_col = None
            for c in error_df.columns:
                if str(c).strip().upper() == 'NAME1':
                    name1_col = c
                    break
            if name1_col is None:
                name1_col = self._find_column_alternative(error_df.columns, 'NAME1', table_name)
            if name1_col is None:
                best_col, best_count = (None, 0)
                for c in error_df.columns:
                    try:
                        cnt = (error_df[c].astype(str).str.strip().str.upper() == 'RESERVED').sum()
                        if cnt > best_count:
                            best_count, best_col = (cnt, c)
                    except Exception:
                        pass
                if best_col and best_count > 0:
                    name1_col = best_col
            if name1_col and name1_col in error_df.columns:
                val_str = error_df[name1_col].astype(str).str.strip().str.upper()
                error_df = error_df[val_str != 'RESERVED'].copy()
                error_count = len(error_df)
                if error_df.empty:
                    return
        if str(table_name or '').strip().upper() == 'ADR2':
            error_df = self._dedupe_adr2_by_partner(error_df, log_prefix=f'      [{rule_code}] ')
            if error_df.empty:
                return
            error_count = len(error_df)
        if rule_code == 'RCCONF_39.5':

            def _norm(s):
                return str(s).strip().upper().replace('_', '').replace(' ', '')
            persnumber_col = next((c for c in error_df.columns if _norm(c) in ('PERSNUMBER', 'PERSONNUMBER') or 'PERSNUMBER' in _norm(c)), None)
            if persnumber_col is not None:
                s = error_df[persnumber_col].astype(str).str.strip().str.upper()
                empty_mask = error_df[persnumber_col].isna() | (s == '') | s.isin(['NONE', 'NAN', 'NULL', '-', '.'])
                error_df = error_df.loc[empty_mask].copy()
                error_count = len(error_df)
                if error_df.empty:
                    return
        if rule_code in ['RCCONF_39.5', 'RCCONF_39.5.2']:
            from utils.ru_tel_format import is_valid_rccconf_39_5_value
            tel_col = None
            if 'DQ_COLUMN_CHECKED' in error_df.columns:
                try:
                    cn = error_df['DQ_COLUMN_CHECKED'].iloc[0]
                    if cn and str(cn).strip() and (str(cn).strip() in error_df.columns):
                        tel_col = str(cn).strip()
                except Exception:
                    pass
            if tel_col is None:
                for c in error_df.columns:
                    if c in ('DQ_ERROR_TYPE', 'DQ_RULE_CODE', 'DQ_COLUMN_CHECKED', 'DQ_ERROR_DESCRIPTION', 'DQ_RULE_DESCRIPTION'):
                        continue
                    cn = str(c).upper().replace('_', '').replace(' ', '')
                    if 'TELNUMBER' in cn or 'TELNR' in cn or ('TEL' in cn and 'NUM' in cn):
                        tel_col = c
                        break
            _fmt_ok = lambda v: is_valid_rccconf_39_5_value(v, rule_code)
            if tel_col is not None:
                drop_mask = error_df[tel_col].apply(_fmt_ok)
            else:
                drop_mask = pd.Series(False, index=error_df.index)
                for c in error_df.columns:
                    if c in ('DQ_ERROR_TYPE', 'DQ_RULE_CODE', 'DQ_COLUMN_CHECKED', 'DQ_ERROR_DESCRIPTION', 'DQ_RULE_DESCRIPTION'):
                        continue
                    drop_mask = drop_mask | error_df[c].apply(_fmt_ok)
            if drop_mask.any():
                before = len(error_df)
                error_df = error_df.loc[~drop_mask].copy()
                error_count = len(error_df)
                if before > error_count:
                    print(f'      [{rule_code}] Убраны из ошибок номера с валидным форматом: {before - error_count} строк, осталось {error_count}')
            if error_df.empty:
                return
            # DIAG: почему массовый fail по формату TEL_NUMBER
            if rule_code in ['RCCONF_39.5', 'RCCONF_39.5.2'] and tel_col and len(error_df) > 1000:
                try:
                    from utils.ru_tel_format import tel_to_digits
                    digs = error_df[tel_col].map(tel_to_digits)
                    lens = digs.str.len().value_counts().head(6)
                    prefixes = digs.str[:2].value_counts().head(8)
                    print(f'      [DIAG] {rule_code}: top len(digits) среди ошибок: {dict(lens)}')
                    print(
                        f'      [DIAG] {rule_code}: top prefix2: {dict(prefixes)} '
                        '(валидны только 10 цифр не с 8 / 11 цифр с 8)'
                    )
                except Exception:
                    pass
        error_df, error_count, total_rows, is_suspicious = self._drop_material_duplicate_error_rows(
            rule_code, table_name, error_df, error_count, total_rows, is_suspicious
        )
        if error_df is None or error_df.empty:
            return
        key = f'{rule_code}_{table_name}'
        limit_errors = self._error_save_limit(rule_code, table_name)
        unlimited = limit_errors is None
        if unlimited:
            print(f'      [SAVE-ALL] {rule_code} ({table_name}): лимит отключён — пишем все ошибки ({int(error_count):,})')
        total_error_count = int(error_count)
        if len(error_df) > error_count * 1.1:
            print(f'      [WARN] Для {rule_code} ({table_name}): error_df содержит {len(error_df)} строк, но error_count={error_count}')
            if error_count > 0:
                error_df = error_df.head(error_count)
            else:
                print(f'      [ERROR] error_count=0, но error_df не пустой. Пропускаем сохранение.')
                return
        error_df_to_save = error_df.copy()
        is_truncated = False
        if key in self.rule_errors:
            existing_count = self.rule_errors[key].get('error_count', 0)
            existing_df = self.rule_errors[key]['error_df']
            if (not unlimited) and existing_count >= limit_errors:
                print(f'      [WARN] {rule_code} ({table_name}): уже накоплено {existing_count:,} ошибок (лимит {limit_errors:,}), новые ошибки не добавляются')
                return
            combined_df = pd.concat([existing_df, error_df_to_save], ignore_index=True)
            total_combined = len(combined_df)
            if rule_code in ['RCCONF_39.5', 'RCCONF_39.5.2']:
                from utils.ru_tel_format import is_valid_rccconf_39_5_value
                tel_col = None
                if 'DQ_COLUMN_CHECKED' in combined_df.columns:
                    try:
                        cn = combined_df['DQ_COLUMN_CHECKED'].iloc[0]
                        if cn and str(cn).strip() in combined_df.columns:
                            tel_col = str(cn).strip()
                    except Exception:
                        pass
                if tel_col is None:
                    tel_col = next((c for c in combined_df.columns if 'TEL' in str(c).upper() and ('NUMBER' in str(c).upper() or 'NR' in str(c).upper() or 'NUM' in str(c).upper())), None)
                if tel_col is not None:
                    drop = combined_df[tel_col].apply(lambda v: is_valid_rccconf_39_5_value(v, rule_code))
                else:
                    drop = pd.Series(False, index=combined_df.index)
                    for c in combined_df.columns:
                        if 'DQ_' in str(c):
                            continue
                        drop = drop | combined_df[c].apply(lambda v: is_valid_rccconf_39_5_value(v, rule_code))
                if drop.any():
                    combined_df = combined_df.loc[~drop].copy()
                    total_combined = len(combined_df)
            if self.load_profile == 'material' and combined_df is not None and not combined_df.empty:
                before_combined = len(combined_df)
                combined_df = combined_df.drop_duplicates()
                removed_combined = before_combined - len(combined_df)
                if removed_combined:
                    print(
                        f'      [INFO] {rule_code} ({table_name}): из ошибочных строк убрано полных дубликатов {removed_combined:,} (осталось {len(combined_df):,})',
                        flush=True,
                    )
                    total_combined = len(combined_df)
                    total_error_count = max(0, int(total_error_count) - removed_combined)
                    total_rows = max(int(total_error_count), int(total_rows) - removed_combined)
                    is_suspicious = self._check_if_suspicious(rule_code, total_error_count, total_rows)
                    self._shrink_material_result_for_duplicate_errors(rule_code, table_name, removed_combined)
            if (not unlimited) and total_combined > limit_errors:
                combined_df = combined_df.head(limit_errors)
                is_truncated = True
                print(f'      [WARN] {rule_code} ({table_name}): ошибок {total_combined:,}, сохранено только {limit_errors:,} (первые {limit_errors:,})')
            saved_rows = len(combined_df)
            is_truncated = is_truncated or ((not unlimited) and (saved_rows < total_error_count or self.rule_errors[key].get('is_truncated', False)))
            if is_truncated and (not unlimited) and saved_rows >= limit_errors:
                print(f'      [WARN] {rule_code} ({table_name}): ошибок {total_error_count:,}, сохранено только {saved_rows:,} (первые {limit_errors:,})')
            self.rule_errors[key] = {'rule_code': rule_code, 'table_name': table_name, 'error_df': combined_df, 'error_count': total_error_count, 'total_error_count': total_error_count, 'saved_error_count': saved_rows, 'is_suspicious': is_suspicious, 'total_rows': total_rows, 'is_truncated': is_truncated}
        else:
            if (not unlimited) and len(error_df_to_save) > limit_errors:
                error_df_to_save = error_df_to_save.head(limit_errors)
                is_truncated = True
                print(f'      [WARN] {rule_code} ({table_name}): ошибок {total_error_count:,}, сохранено только {limit_errors:,} (первые {limit_errors:,})')
            saved_rows = len(error_df_to_save)
            is_truncated = (not unlimited) and (is_truncated or saved_rows < total_error_count)
            self.rule_errors[key] = {'rule_code': rule_code, 'table_name': table_name, 'error_df': error_df_to_save, 'error_count': total_error_count, 'total_error_count': total_error_count, 'saved_error_count': saved_rows, 'is_suspicious': is_suspicious, 'total_rows': total_rows, 'is_truncated': is_truncated}

    def _check_if_suspicious(self, rule_code, error_count, total_rows):
        if rule_code in ['RCCONF_12.2', 'RCCONF_12.3']:
            return True
        if error_count > 1000000:
            return True
        if total_rows > 0 and error_count / total_rows > self.MASS_ERROR_THRESHOLD:
            return True
        if rule_code == 'RCCONF_15.1' and total_rows > 0 and (error_count / total_rows > 0.3):
            return True
        return False

    def _save_rule_result(self, rule_info, total_rows, error_count, execution_time, timestamp, is_suspicious, filtered_adr2_addr_partner_df=None, scope_comment=''):
        """Итог одного правила: сколько записей смотрели, сколько ошибок, какой статус."""
        passed_count = total_rows - error_count
        total_records_evaluated = passed_count + error_count
        success_rate = passed_count / total_records_evaluated * 100 if total_records_evaluated > 0 else 0
        if total_records_evaluated == 0:
            status = 'ОШИБКА ВЫПОЛНЕНИЯ'
            status_color = 'red'
        elif error_count == 0:
            status = 'УСПЕШНО'
            status_color = 'green'
        elif is_suspicious:
            if error_count > self.MAX_ERRORS_TO_SAVE:
                status = 'МАССОВЫЕ ОШИБКИ'
            else:
                status = 'ПОДОЗРИТЕЛЬНО'
            status_color = 'orange'
        else:
            status = 'ОШИБКИ'
            status_color = 'red'
        rule_code = rule_info['rule_code']
        table_name = rule_info['table_name']
        key = f'{rule_code}_{table_name}'
        stored = self.rule_errors.get(key, {})
        has_errors_saved = stored.get('error_df') is not None and (not stored.get('error_df').empty)
        saved_rows = int(stored.get('saved_error_count') or (len(stored['error_df']) if has_errors_saved else 0))
        is_truncated = bool(stored.get('is_truncated', False))
        if error_count > 0 and is_truncated:
            error_file_status = f'[!] Частично ({saved_rows:,} из {error_count:,})' if has_errors_saved else 'Нет (не сохранено)'
        elif error_count > 0:
            error_file_status = 'Есть' if has_errors_saved else 'Нет (не сохранено)'
        else:
            error_file_status = 'Нет'
        comments = ''
        if total_records_evaluated == 0:
            comments = 'Правило не смогло оценить ни одной строки (total_rows=0, errors=0). Проверьте техническое условие и входные данные.'
        if error_count > 0 and is_truncated:
            comments = f'[!] ВНИМАНИЕ: Всего ошибок {error_count:,}, сохранено только первые {saved_rows:,}! Обратите внимание!'
        elif is_suspicious and total_records_evaluated > 0:
            error_percent = error_count / total_records_evaluated * 100
            comments = f'ПОДОЗРИТЕЛЬНО: {error_percent:.1f}% ДАННЫХ С ОШИБКАМИ - ПРОВЕРИТЬ ЛОГИКУ ПРАВИЛА'
        if scope_comment:
            comments = f'{comments} {scope_comment}'.strip() if comments else scope_comment
        result = {'rule_code': rule_info['rule_code'], 'rule_description': rule_info['rule_description'], 'quality_category': rule_info['quality_category'], 'table_name': rule_info['table_name'], 'column_checked': rule_info.get('original_column', ''), 'matched_column': rule_info['matched_column'], 'total_records': total_records_evaluated, 'passed': passed_count, 'failed': error_count, 'total_evaluated': total_records_evaluated, 'success_rate_%': round(success_rate, 2), 'execution_time_sec': round(execution_time, 2), 'check_date': timestamp, 'status': status, 'status_color': status_color, 'error_file': error_file_status, 'comments': comments}
        rule_code = str(rule_info.get('rule_code', '')).strip()
        # ADR2: «Всего записей» — пары ADDRNUMBER+PARTNER после фильтра правила, отдельный файл списка не пишется.
        if rule_code == 'RCCOMP_375.1.2':
            result['filtered_adr2_count'] = total_rows
            result['filtered_adr2_file'] = ''
        elif filtered_adr2_addr_partner_df is not None and (not filtered_adr2_addr_partner_df.empty):
            result['filtered_adr2_count'] = len(filtered_adr2_addr_partner_df)
            result['filtered_adr2_file'] = ''
        self._append_result(result)
    ADR2_RULE_PARTNERS_TABLE = 'adr2_rule_partners'
    ADR2_RULE_ERRORS_TABLE = 'adr2_rule_errors'

    def _insert_adr2_partners_batch(self, rows: list, rule_code: str=None, run_ts: str=None):
        if not rows or not getattr(self, 'db_path', None):
            return
        try:
            import sqlite3
            r0 = rows[0]
            rule_code = rule_code or (r0[0] if len(r0) >= 4 else None)
            run_ts = run_ts or (r0[1] if len(r0) >= 4 else None)
            if not rule_code or not run_ts:
                return
            has_aufsd = len(r0) >= 5
            key = (rule_code, run_ts)
            cleared = getattr(self, '_adr2_partners_cleared', None)
            if cleared is None:
                self._adr2_partners_cleared = set()
                cleared = self._adr2_partners_cleared
            conn = connect_sqlite(self.db_path)
            if key not in cleared:
                conn.execute('\n                    CREATE TABLE IF NOT EXISTS ' + self.ADR2_RULE_PARTNERS_TABLE + ' (\n                        rule_code TEXT NOT NULL,\n                        run_ts TEXT NOT NULL,\n                        ADDRNUMBER TEXT,\n                        PARTNER TEXT,\n                        AUFSD TEXT\n                    )\n                ')
                try:
                    info = conn.execute('PRAGMA table_info(' + self.ADR2_RULE_PARTNERS_TABLE + ')').fetchall()
                    col_names = [c[1] for c in info]
                    if 'AUFSD' not in col_names:
                        conn.execute('ALTER TABLE ' + self.ADR2_RULE_PARTNERS_TABLE + ' ADD COLUMN AUFSD TEXT')
                except Exception:
                    pass
                conn.execute('DELETE FROM ' + self.ADR2_RULE_PARTNERS_TABLE + ' WHERE rule_code = ? AND run_ts = ?', (rule_code, run_ts))
                cleared.add(key)
            if has_aufsd:
                conn.executemany('INSERT INTO ' + self.ADR2_RULE_PARTNERS_TABLE + ' (rule_code, run_ts, ADDRNUMBER, PARTNER, AUFSD) VALUES (?, ?, ?, ?, ?)', rows)
            else:
                conn.executemany('INSERT INTO ' + self.ADR2_RULE_PARTNERS_TABLE + ' (rule_code, run_ts, ADDRNUMBER, PARTNER, AUFSD) VALUES (?, ?, ?, ?, ?)', [(r[0], r[1], r[2], r[3], '') for r in rows])
            conn.commit()
            conn.close()
        except Exception as e:
            print(f'      [WARN] Вставка пачки в {self.ADR2_RULE_PARTNERS_TABLE}: {e}')

    def _save_adr2_partners_to_db(self, rule_code: str, run_ts: str, addr_partner_df: pd.DataFrame):
        if addr_partner_df is None or addr_partner_df.empty or (not rule_code):
            return
        try:
            import sqlite3
            conn = connect_sqlite(self.db_path)
            conn.execute('\n                CREATE TABLE IF NOT EXISTS ' + self.ADR2_RULE_PARTNERS_TABLE + ' (\n                    rule_code TEXT NOT NULL,\n                    run_ts TEXT NOT NULL,\n                    ADDRNUMBER TEXT,\n                    PARTNER TEXT\n                )\n            ')
            conn.execute('DELETE FROM ' + self.ADR2_RULE_PARTNERS_TABLE + ' WHERE rule_code = ? AND run_ts = ?', (rule_code, run_ts))
            rows = [(rule_code, run_ts, str(row.get('ADDRNUMBER', '') or '').strip(), str(row.get('PARTNER', '') or '').strip()) for _, row in addr_partner_df.iterrows()]
            conn.executemany('INSERT INTO ' + self.ADR2_RULE_PARTNERS_TABLE + ' (rule_code, run_ts, ADDRNUMBER, PARTNER) VALUES (?, ?, ?, ?)', rows)
            conn.commit()
            conn.close()
            print(f'      [DB] Записано {len(addr_partner_df):,} партнёров в таблицу {self.ADR2_RULE_PARTNERS_TABLE} для правила {rule_code}')
        except Exception as e:
            print(f'      [WARN] Запись в таблицу {self.ADR2_RULE_PARTNERS_TABLE}: {e}')

    def _save_adr2_rule_errors_to_db(self, error_df: pd.DataFrame, rule_code: str, run_ts: str):
        if error_df is None or error_df.empty:
            return
        if not getattr(self, 'db_path', None):
            return
        if not run_ts or not rule_code:
            return
        try:
            import sqlite3
            conn = connect_sqlite(self.db_path)
            adr2_info = conn.execute('PRAGMA table_info("ADR2")').fetchall()
            if not adr2_info:
                conn.close()
                print(f'      [WARN] ADR2: таблица не найдена в БД, запись ошибок пропущена')
                return
            adr2_cols = [r[1] for r in adr2_info]
            adr2_col_types = {r[1]: r[2] or 'TEXT' for r in adr2_info}
            rename_map = {}
            for df_col in error_df.columns:
                for schema_col in adr2_cols:
                    if str(df_col).upper() == str(schema_col).upper() and df_col != schema_col:
                        rename_map[df_col] = schema_col
                        break
            df = error_df.rename(columns=rename_map).copy()
            extra_cols = [c for c in df.columns if c not in adr2_cols]
            data_cols = adr2_cols + extra_cols
            table = self.ADR2_RULE_ERRORS_TABLE
            exists = conn.execute("SELECT 1 FROM sqlite_master WHERE type='table' AND name=?", (table,)).fetchone()
            desired_cols = ['run_ts', 'rule_code'] + data_cols
            if not exists:
                col_defs = ['"run_ts" TEXT NOT NULL', '"rule_code" TEXT NOT NULL']
                for c in data_cols:
                    c_type = adr2_col_types.get(c, 'TEXT') or 'TEXT'
                    col_defs.append(f'"{c}" {c_type}')
                col_defs_sql = ', '.join(col_defs)
                conn.execute(f'CREATE TABLE IF NOT EXISTS "{table}" ({col_defs_sql})')
            existing_cols = {r[1] for r in conn.execute(f'PRAGMA table_info("{table}")').fetchall()}
            for c in desired_cols:
                if c not in existing_cols:
                    conn.execute(f'ALTER TABLE "{table}" ADD COLUMN "{c}" TEXT')
            conn.execute(f'DELETE FROM "{table}" WHERE run_ts = ? AND rule_code = ?', (run_ts, rule_code))
            df_insert = df.copy()
            df_insert['run_ts'] = run_ts
            df_insert['rule_code'] = rule_code
            for c in desired_cols:
                if c not in df_insert.columns:
                    df_insert[c] = None
            df_insert = df_insert[desired_cols]
            df_insert = df_insert.where(pd.notnull(df_insert), None)
            cols_sql = ', '.join([f'"{c}"' for c in desired_cols])
            placeholders = ', '.join(['?'] * len(desired_cols))
            insert_sql = f'INSERT INTO "{table}" ({cols_sql}) VALUES ({placeholders})'
            values = df_insert.to_numpy(dtype=object)
            chunk_size = 5000
            for start in range(0, len(values), chunk_size):
                chunk = values[start:start + chunk_size]
                conn.executemany(insert_sql, [tuple(r) for r in chunk])
            conn.commit()
            conn.close()
            print(f'   [DB] ADR2 errors saved: table={table}, rule={rule_code}, run_ts={run_ts}, rows={len(df_insert):,}')
        except Exception as e:
            print(f'   [WARN] Не удалось сохранить ADR2 ошибки в БД: {e}')

    def run(self, specific_table: str=None, table_list: list=None, only_rule_codes: set | None=None, *, report_owners: set[str] | None=None):
        print(f'\n' + '=' * 100)
        print(f'\x1b[1mЗАПУСК СИСТЕМЫ ПРОВЕРКИ КАЧЕСТВА\x1b[0m')
        print(f'=' * 100)
        if table_list:
            print(f'[INFO] Проверяем выбранные таблицы: {len(table_list)} шт.')
        elif specific_table:
            print(f'[INFO] Проверяем только таблицу: {specific_table}')
        else:
            print(f'[INFO] Проверяем все таблицы')
        if only_rule_codes:
            print(f'[INFO] Изолированный режим: только правила {sorted(only_rule_codes)}')
        print(f'[INFO] Настройки: все ошибки пишутся в Excel (лист до {self.EXCEL_MAX_ROWS - 1:,} строк, дальше следующий лист)')
        print(f'=' * 100)
        results_df = self.run_quality_checks_fast(
            specific_table=specific_table, table_list=table_list,
            only_rule_codes=only_rule_codes, report_owners=report_owners,
        )
        if not results_df.empty:
            print(f'\n' + '=' * 100)
            print(f'\x1b[1mПРОВЕРКА ЗАВЕРШЕНА УСПЕШНО!\x1b[0m')
            print(f'=' * 100)
            if specific_table:
                report_name = f'{self.report_prefix}_{self._safe_filename_token(specific_table)}.xlsx'
            elif table_list and len(table_list) == 1:
                report_name = f'{self.report_prefix}_{self._safe_filename_token(table_list[0])}.xlsx'
            else:
                report_name = f'{self.report_prefix}.xlsx'
            report_path = getattr(self, 'last_stable_report_path', None) or getattr(self, 'last_report_path', None) or os.path.join(self.output_dir, report_name)
            print(f'   Отчет: {report_path}')
            if getattr(self, 'last_errors_dir', None) and os.path.isdir(self.last_errors_dir):
                saved_n = len(getattr(self, 'saved_error_files', {}) or {})
                print(f'   Ошибки: {self.last_errors_dir} ({saved_n} файлов)')
            elif self.rule_errors:
                ts = getattr(self, 'last_file_timestamp', '') or ''
                print(f'   Ошибки: {os.path.join(self.output_dir, "errors_" + ts)} ({len(self.rule_errors)} правил с ошибками в памяти)')
            adr2_with_data = [r for r in self.results or [] if str(r.get('table_name', '')).strip().upper() == 'ADR2' and r.get('filtered_adr2_count')]
            if adr2_with_data:
                print(f'   ADR2 — список партнёров по правилам: таблица «{self.ADR2_RULE_PARTNERS_TABLE}» в БД (rule_code, run_ts, ADDRNUMBER, PARTNER)')
        else:
            print(f'\n[INFO] Нет результатов проверки')

    def list_available_tables(self):
        db_path = getattr(self, 'db_path', None)
        if not db_path or not os.path.isfile(db_path):
            print(f'\n[ERROR] Файл базы не найден: {db_path}')
            return []
        conn = connect_sqlite(db_path)
        try:
            rows = conn.execute(
                "SELECT name FROM sqlite_master WHERE type = 'table' AND name NOT LIKE 'sqlite_%' ORDER BY name COLLATE NOCASE"
            ).fetchall()
        finally:
            conn.close()
        tables = [str(row[0]) for row in rows if row and str(row[0]).strip()]
        print(f'\n[INFO] Таблицы в БД: {db_path}')
        print('=' * 50)
        for i, table in enumerate(tables, 1):
            print(f'{i:3}. {table}')
        print('=' * 50)
        print(f'[INFO] Всего таблиц в БД: {len(tables)}')
        return tables
    DFKKBPTAXNUM_ALIASES = ('DFKKBPTAXNUM1', 'DFKKBPTAXNUM2', 'DFKKBPTAXNUM3', 'DFKKBPTAXNUM5')
    DFKKBPTAXNUM_SHARED_RULE_CODES = frozenset({'RCCONF_52.4', 'RCCONF_52.3', 'RCCONF_52.2', 'RCCOMP_52.2'})
    TAXNUM_SAME_ROW_RULES = frozenset({'RCCONF_50.11', 'RCCONF_52.11', 'RCCONF_54.9', 'RCCONF_63.7'})
    TAXNUM_FORMAT_RULES = frozenset({'RCCONF_50.1', 'RCCONF_52.1', 'RCCONF_54.1', 'RCCONF_63.1'})
    RCCOMP_149_RULES = frozenset({'RCCOMP_149.1', 'RCCOMP_149.2'})
    RCCOMP_149_ORDER_BLOCK_SKIP = frozenset({'S', 'SP', 'E', 'G', 'S2', 'S3', 'S4', 'S5', 'S9', 'R', 'U', 'S1', 'SY', 'IA', 'IB', 'RN'})
    # Коллега: IF NOT LIKE '90%' THEN skip ≈ «если не 9038 — забить» → оцениваем только KTOKD=9038.
    RCCOMP_149_ACCOUNT_GROUP_ONLY = frozenset({'9038'})
    # RCCOMP_149.1 = Completeness по PARVW: у клиента в SO 01-01/04-02
    # достаточно ХОТЯ БЫ ОДНОГО PF из списка (EXISTS / any). KUNN2 НЕ проверяем.
    # Ошибка только если нет ни одного кода из списка (после DE→EN).
    # RCCOMP_149.2 = та же EXISTS-логика, но один код ZW + scope KVGR4='IN'.
    RCCOMP_149_1_REQUIRED_PF = frozenset({'BP', 'PY', 'ZY', 'SP', 'SH', 'YR'})
    RCCOMP_149_2_REQUIRED_PF = frozenset({'ZW'})
    # Зафиксированные DE→EN псевдонимы PARVW (замена при проверке и в ошибках).
    # YR / ZY уже EN — без маппинга.
    RCCOMP_149_PARVW_ALIASES = {
        'AG': 'SP',  # Sold-to
        'WE': 'SH',  # Ship-to
        'RG': 'PY',  # Payer
        'RE': 'BP',  # Bill-to
    }
    KNVV_ORDER_BLOCK_BLOCKED = frozenset({'S', 'NH', 'S3', 'S4', 'SY', 'U', 'R', 'PR'})
    # В отчёт KNVV не попадают строки с SOrg./VKORG = 3600 или 3900
    KNVV_SORG_EXCLUDE = frozenset({'3600', '3900'})
    KNVV_DM_SALES_ORG_SCOPE_RULES = frozenset({
        'RCCOMP_142.1', 'RCCOMP_143.1', 'RCCOMP_144.1', 'RCCOMP_153.1', 'RCCOMP_154.1',
        'RCCOMP_163.1', 'RCCOMP_164.1', 'RCCOMP_170.1', 'RCCOMP_148.1',
        'RCCONF_143.7', 'RCCONF_154.4', 'RCCONF_154.1', 'RCCONF_170.7', 'RCCONF_164.1',
    })
    TABLE_UNIQUE_PARTNER = ('ZBUT0000P3VVI9', 'ZBUT0000P', 'ZBUT0000P3VV19')
    AUSP_TABLE_GROUP = ('AUSP_143', 'AUSP_601', 'AUSP_148', 'AUSP_151')

    def _get_dfkkbptaxnum_type_from_table(self, table_name):
        m = re.match('DFKKBPTAXNUM(\\d)$', str(table_name or '').strip(), re.I)
        return int(m.group(1)) if m else None

    def _find_dfkkbptaxnum_taxtype_column(self, df, table_name=None):
        if df is None or df.empty:
            return None
        cols = list(df.columns)
        root = parent_dir
        for rel in ('json files/conf_dfkkbptaxnum.json', 'config/conf_dfkkbptaxnum.json'):
            path = os.path.join(root, rel)
            if not os.path.isfile(path):
                continue
            try:
                with open(path, 'r', encoding='utf-8') as f:
                    cfg = json.load(f)
                for key in ('taxtype_column', 'taxtype_column_name'):
                    cand = cfg.get(key)
                    if not cand:
                        continue
                    if cand in cols:
                        return cand
                    for c in cols:
                        if str(c).strip().upper() == str(cand).strip().upper():
                            return c
                for alt in cfg.get('taxtype_column_alternatives') or cfg.get('taxtype_columns') or []:
                    if alt in cols:
                        return alt
                    for c in cols:
                        if str(c).strip().upper() == str(alt).strip().upper():
                            return c
            except Exception:
                pass
        resolved = self._resolve_column_for_rule(df, 'TAXTYPE', table_name) if table_name else None
        if resolved and resolved in cols:
            return resolved
        for col in cols:
            cu = str(col).upper().replace(' ', '').replace('_', '')
            if cu in ('TAXNUMBERCATEGORY', 'TAXTYPE', 'TAXTYP', 'TAXNUMTYPE', 'TYPE') or 'TAXTYPE' in cu:
                return col
        return None

    def _scope_dfkkbptaxnum_by_taxtype(self, df, table_name):
        typ = self._get_dfkkbptaxnum_type_from_table(table_name)
        if typ is None or df is None or df.empty:
            return df, None
        type_col = self._find_dfkkbptaxnum_taxtype_column(df, table_name)
        if not type_col or type_col not in df.columns:
            print(f'      [WARN] [{table_name}] Tax_Number_Category не найдена — «всего записей» по всей таблице ({len(df):,})')
            return df, len(df)
        type_ser = df[type_col].astype(str).str.strip()
        numeric_type = pd.to_numeric(type_ser, errors='coerce')
        want_ru = f'RU{typ}'
        mask = (numeric_type == typ) | (type_ser == str(typ)) | (type_ser.str.upper() == want_ru)
        scoped = df.loc[mask].copy()
        baseline = len(scoped)
        before = len(df)
        if before != baseline:
            print(f"      [FILTER] {table_name}: «всего записей» только Tax_Number_Category={want_ru} -> {baseline:,} из {before:,}")
        else:
            print(f"      [FILTER] {table_name}: «всего записей» по Tax_Number_Category={want_ru}: {baseline:,}")
        return scoped, baseline

    def _taxnum_same_as_other_source(self, df):
        mm = self.memory_manager
        if mm is not None:
            for key in list(getattr(mm, 'data_cache', {}) or {}):
                if str(key).strip().upper() == 'DFKKBPTAXNUM':
                    full = mm.get_table(key)
                    if full is not None and not full.empty:
                        return full
        return df

    def _process_taxnum_same_as_other(self, rule_code, df, table_name, rule, save_result, timestamp):
        # Знаменатель — весь срез своего типа. Ошибка только когда tax_0..tax_6 заполнены и свой номер совпал с чужим.
        own_by_rule = {'RCCONF_50.11': 1, 'RCCONF_52.11': 2, 'RCCONF_54.9': 3, 'RCCONF_63.7': 5}
        own = own_by_rule.get(rule_code)
        source = self._taxnum_same_as_other_source(df)
        if own is None or source is None or source.empty:
            self._log_skipped_rule(rule, table_name, f'{rule_code}: нет строк DFKKBPTAXNUM', timestamp)
            return (0, 0)
        type_col = self._find_dfkkbptaxnum_taxtype_column(source, 'DFKKBPTAXNUM')
        tax_col = self._resolve_column_for_rule(source, 'TAXNUM', 'DFKKBPTAXNUM')
        if not tax_col:
            for cand in ('TAXNUM', 'Tax_Number', 'TAX_NUMBER'):
                hit = next((c for c in source.columns if str(c).strip().upper() == cand.upper()), None)
                if hit:
                    tax_col = hit
                    break
        partner_col = self._find_partner_column(source, 'DFKKBPTAXNUM')
        if partner_col is None:
            partner_col = next((c for c in source.columns if str(c).strip().upper() == 'PARTNER'), None)
        if not type_col or not tax_col or not partner_col:
            self._log_skipped_rule(
                rule, table_name,
                f'{rule_code}: нет TAXTYPE/TAXNUM/PARTNER (cols: {list(source.columns)[:12]})',
                timestamp,
            )
            return (0, 0)

        type_raw = source[type_col].astype(str).str.strip().str.upper()
        ru_num = type_raw.str.extract(r'^RU(\d)$', expand=False)
        plain_num = pd.to_numeric(type_raw, errors='coerce')
        type_n = plain_num.where(ru_num.isna(), pd.to_numeric(ru_num, errors='coerce'))
        tax_s = source[tax_col].map(lambda v: '' if pd.isna(v) else str(v).strip())
        tax_s = tax_s.str.replace(r'\.0$', '', regex=True)
        tax_s = tax_s.where(~tax_s.str.lower().isin({'', 'none', 'null', 'nan', 'na', '<na>', '-'}), '')
        partner_s = source[partner_col].map(self._norm_customer_partner_key)

        required_types = [0, 1, 2, 3, 4, 5, 6]
        other_types = [t for t in required_types if t != own]
        own_scope = (type_n == own)
        own_empty = int((own_scope & tax_s.eq('')).sum())

        filled = pd.DataFrame({'_p': partner_s, '_t': type_n, '_v': tax_s})
        filled = filled.loc[filled['_v'].ne('') & filled['_t'].notna() & filled['_p'].ne('')]
        filled['_t'] = filled['_t'].astype(int)
        filled = filled.drop_duplicates(['_p', '_t'], keep='first')
        wide = filled.pivot(index='_p', columns='_t', values='_v') if not filled.empty else pd.DataFrame(columns=required_types)
        for t in required_types:
            if t not in wide.columns:
                wide[t] = pd.NA

        own_df = source.loc[own_scope & partner_s.ne('')].copy()
        error_mask = pd.Series(False, index=own_df.index)
        matched_type = pd.Series('', index=own_df.index, dtype=object)
        matched_value = pd.Series('', index=own_df.index, dtype=object)
        evaluated_count = 0
        if not own_df.empty:
            own_df['_p'] = partner_s.loc[own_df.index]
            own_df['_own'] = tax_s.loc[own_df.index]
            compared = own_df.join(wide[other_types], on='_p')

            def _tax_filled(series):
                text = series.astype(str).str.strip()
                return series.notna() & text.ne('') & ~text.str.lower().isin(['none', 'null', 'nan', 'na', '<na>'])

            ready = _tax_filled(compared['_own'])
            for t in other_types:
                ready = ready & _tax_filled(compared[t])
            evaluated = compared.loc[ready]
            evaluated_count = int(len(evaluated))
            skipped_incomplete = int(len(compared) - evaluated_count)
            print(
                f'      [CHECK] {rule_code}: пропуск, пока любой из tax_0..tax_6 пустой: {skipped_incomplete:,}; '
                f'к сравнению допущены: {evaluated_count:,}'
            )
            if not evaluated.empty:
                for t in other_types:
                    other_val = evaluated[t].astype(str).str.strip()
                    hit = evaluated['_own'].astype(str) == other_val
                    new_hit = hit & ~error_mask.reindex(evaluated.index).fillna(False)
                    error_mask = error_mask.reindex(evaluated.index).fillna(False) | hit
                    matched_type = matched_type.reindex(evaluated.index).fillna('')
                    matched_value = matched_value.reindex(evaluated.index).fillna('')
                    matched_type = matched_type.where(~new_hit, str(t))
                    matched_value = matched_value.where(~new_hit, other_val)
                own_df = evaluated
                error_mask = error_mask.reindex(own_df.index).fillna(False)
        total_rows = int(own_scope.sum())
        error_count = int(error_mask.fillna(False).sum()) if len(error_mask) else 0
        print(
            f'      [CHECK] {rule_code}: строк TAXNUM{own}={total_rows:,}, пустых={own_empty:,}, '
            f'с полным набором={evaluated_count:,}, совпадений={error_count:,}'
        )
        if error_count == 0:
            print(f'      [CHECK] {rule_code}: ошибок нет')

        validator = ConformityValidator({
            'rule_code': rule_code,
            'rule_description': rule.get('rule_description', ''),
            'quality_category': 'Conformity',
            'table_name': table_name,
            'matched_column': tax_col,
            'original_column': 'TAXNUM',
        })
        err_desc = f'TAXNUM{own} совпадает с другим налоговым номером того же клиента. Пустое значение пропущено.'
        error_df = validator._prepare_error_dataframe(own_df, error_mask, 'CONFORMITY', err_desc) if error_count else None
        if error_df is not None and not error_df.empty:
            error_df = error_df.copy()
            error_df['LOOKUP_OTHER_TAX_TYPE'] = matched_type.loc[error_mask].values
            error_df['LOOKUP_OTHER_TAXNUM'] = matched_value.loc[error_mask].values
            error_df['DQ_COLUMN_CHECKED'] = f'{tax_col},LOOKUP_OTHER_TAXNUM'
        error_df, error_count = self._forgive_customer_error_frame(rule_code, error_df, error_count)
        is_suspicious = self._check_if_suspicious(rule_code, error_count, total_rows)
        if save_result:
            rule_info = {
                'rule_code': rule_code,
                'rule_description': rule.get('rule_description', 'Unknown rule'),
                'quality_category': 'Conformity',
                'table_name': table_name,
                'original_column': 'TAXNUM',
                'matched_column': tax_col,
            }
            if self._parallel_lock:
                with self._parallel_lock:
                    self._save_rule_result(rule_info, total_rows, error_count, 0, timestamp, is_suspicious)
                    if error_df is not None and not error_df.empty:
                        self._save_rule_error_with_limit(rule_code, table_name, error_df, error_count, is_suspicious, total_rows=total_rows)
            else:
                self._save_rule_result(rule_info, total_rows, error_count, 0, timestamp, is_suspicious)
                if error_df is not None and not error_df.empty:
                    self._save_rule_error_with_limit(rule_code, table_name, error_df, error_count, is_suspicious, total_rows=total_rows)
        elif error_df is not None and not error_df.empty:
            self._save_rule_error_with_limit(rule_code, table_name, error_df, error_count, is_suspicious, total_rows=total_rows)
        return (error_count, total_rows)

    def _norm_knvv_so_code_val(self, value):
        if value is None or (isinstance(value, float) and pd.isna(value)):
            return ''
        if isinstance(value, bytes):
            try:
                value = value.decode('utf-8', errors='ignore')
            except Exception:
                value = str(value)
        s = str(value).replace('\ufeff', '').replace('\xa0', ' ').strip().strip("'").strip('"')
        if not s or s.lower() in ('none', 'null', 'nan', 'na', '<na>', 'nat'):
            return ''
        try:
            if isinstance(value, (int, float)) and (not pd.isna(value)) and float(value) == int(float(value)):
                return str(int(float(value))).zfill(2)
        except (ValueError, TypeError, OverflowError):
            pass
        s_num = s.replace(',', '.')
        try:
            num = float(s_num)
            if num == int(num):
                return str(int(num)).zfill(2)
        except ValueError:
            pass
        # '04', '4', '01' и т.п.
        digits = re.sub('\\D', '', s)
        if digits.isdigit() and digits != '':
            if set(digits) == {'0'}:
                return '00' if len(digits) >= 2 else '0'.zfill(2)
            return digits.lstrip('0').zfill(2) if digits.lstrip('0') else '00'
        if s.isdigit() and len(s) < 2:
            return s.zfill(2)
        return s.upper()

    def _norm_knvv_so_code_series(self, series):
        if series is None:
            return pd.Series(dtype=str)
        return series.map(self._norm_knvv_so_code_val)

    def _norm_knvv_vkorg_val(self, value) -> str:
        """Нормализация SOrg./VKORG (обычно 4 цифры: 3600, 3900, …)."""
        if value is None or (isinstance(value, float) and pd.isna(value)):
            return ''
        if isinstance(value, bytes):
            try:
                value = value.decode('utf-8', errors='ignore')
            except Exception:
                value = str(value)
        s = str(value).replace('\ufeff', '').replace('\xa0', ' ').strip().strip("'").strip('"')
        if not s or s.lower() in ('none', 'null', 'nan', 'na', '<na>', 'nat'):
            return ''
        if s.endswith('.0') and s[:-2].replace('-', '').isdigit():
            s = s[:-2]
        digits = re.sub('\\D', '', s)
        if not digits or set(digits) == {'0'}:
            return ''
        return digits.zfill(4) if len(digits) <= 4 else digits

    def _norm_knvv_vkorg_series(self, series):
        if series is None:
            return pd.Series(dtype=str)
        return series.map(self._norm_knvv_vkorg_val)

    def _resolve_knvv_vkorg_column(self, df):
        if df is None or df.empty:
            return None
        col = self._resolve_column_for_rule(df, 'VKORG', 'KNVV')
        if col and col in df.columns:
            return col
        for cand in ('VKORG', 'SORG', 'SORG.', 'SALES_ORG', 'SALESORG'):
            hit = next((c for c in df.columns if str(c).strip().upper().replace(' ', '') == cand.replace('.', '')), None)
            if hit:
                return hit
        for c in df.columns:
            cu = str(c).strip().upper().replace(' ', '').replace('_', '').replace('.', '')
            if cu in ('VKORG', 'SORG', 'SALESORG', 'SALESORGANIZATION') or cu.startswith('SORG'):
                return c
        return None

    def _filter_knvv_exclude_sorg(self, df, rule_code):
        """Исключить из отчёта KNVV строки с SOrg./VKORG in (3600, 3900)."""
        if df is None or df.empty:
            return df
        vkorg_col = self._resolve_knvv_vkorg_column(df)
        if not vkorg_col:
            print(f'      [WARN] {rule_code}: колонка SOrg./VKORG не найдена — exclude 3600/3900 не применён')
            return df
        before = len(df)
        vk = self._norm_knvv_vkorg_series(df[vkorg_col])
        blocked = vk.isin(self.KNVV_SORG_EXCLUDE)
        out = df.loc[~blocked].copy()
        n_drop = int(blocked.sum())
        print(
            f'      [FILTER] {rule_code}: KNVV SOrg./VKORG not in {sorted(self.KNVV_SORG_EXCLUDE)} '
            f'[{vkorg_col}] -> {len(out):,}/{before:,} (исключено: {n_drop:,})'
        )
        return out

    def _filter_geo_rule_knvv_scope(self, df, rule_code):
        """RCCONF_383.3/384.3: клиент остаётся, если есть KNVV 01/01, и выпадает, если есть 04/01 или 04/02.

        Канал и сектор — VTWEG и SPART, не VKORG.
        """
        if df is None or df.empty:
            return df, None
        partner_col = next((c for c in df.columns if str(c).strip().upper() == 'PARTNER'), None)
        if not partner_col:
            return df.iloc[0:0].copy(), f'{rule_code}: PARTNER не получен (LOT_GC_ADR→BUT020)'
        knvv_df = self._get_table_for_rules('KNVV')
        if knvv_df is None or knvv_df.empty:
            try:
                self.memory_manager.load_selected_tables_to_ram(['KNVV'], add_reference_tables=False)
                knvv_df = self._get_table_for_rules('KNVV')
            except Exception as e:
                return df.iloc[0:0].copy(), f'{rule_code}: KNVV не загружена ({e})'
        if knvv_df is None or knvv_df.empty:
            return df.iloc[0:0].copy(), f'{rule_code}: KNVV пуста — VTWEG/SPART не определены'
        vtweg_col = self._resolve_column_for_rule(knvv_df, 'VTWEG', 'KNVV')
        spart_col = self._resolve_column_for_rule(knvv_df, 'SPART', 'KNVV')
        if not vtweg_col or vtweg_col not in knvv_df.columns:
            vtweg_col = next((c for c in knvv_df.columns if str(c).strip().upper() in ('VTWEG', 'DCHL')), None)
        if not spart_col or spart_col not in knvv_df.columns:
            spart_col = next((c for c in knvv_df.columns if str(c).strip().upper() in ('SPART', 'DV')), None)
        kunnr_col = self._pick_best_kunnr_column(knvv_df, 'KNVV')
        if not vtweg_col or not spart_col or not kunnr_col:
            return df.iloc[0:0].copy(), f'{rule_code}: в KNVV нет KUNNR/VTWEG/SPART'
        vt = self._norm_knvv_so_code_series(knvv_df[vtweg_col])
        sp = self._norm_knvv_so_code_series(knvv_df[spart_col])
        cust = knvv_df[kunnr_col].apply(self._norm_customer_partner_key)
        known = cust.ne('')
        keys_0101 = set(cust[known & (vt == '01') & (sp == '01')])
        keys_out = set(cust[known & (vt == '04') & sp.isin(['01', '02'])])
        row_key = df[partner_col].apply(self._norm_customer_partner_key)
        keep = row_key.isin(keys_0101) & ~row_key.isin(keys_out)
        print(
            f"      [FILTER] {rule_code}: KNVV {vtweg_col}/{spart_col} 01/01, без 04/01 и 04/02 "
            f"-> {int(keep.sum()):,}/{len(df):,} (клиентов 01/01: {len(keys_0101):,}, исключено 04/xx: {len(keys_out):,})"
        )
        return df.loc[keep].copy(), None

    def _filter_phone_knvv_main_sales(self, df, rule_code):
        """Телефоны с пустым PERSNUMBER: только клиент с KNVV 01/01 и без расширения 04/02."""
        if df is None or df.empty:
            return df, None
        df = self._ensure_adr2_partner(df, rule_code)
        partner_col = next((c for c in df.columns if str(c).strip().upper() == 'PARTNER'), None)
        if not partner_col or self._non_empty_key_count(df[partner_col]) == 0:
            return df.iloc[0:0].copy(), f'{rule_code}: PARTNER не получен (ADR2→BUT020)'
        knvv_df = self._load_knvv_for_rules_join()
        if knvv_df is None or knvv_df.empty:
            return df.iloc[0:0].copy(), f'{rule_code}: KNVV пуста — VTWEG/SPART не определены'
        vtweg_col = self._resolve_column_for_rule(knvv_df, 'VTWEG', 'KNVV')
        spart_col = self._resolve_column_for_rule(knvv_df, 'SPART', 'KNVV')
        if not vtweg_col or vtweg_col not in knvv_df.columns:
            vtweg_col = next((c for c in knvv_df.columns if str(c).strip().upper() in ('VTWEG', 'DCHL')), None)
        if not spart_col or spart_col not in knvv_df.columns:
            spart_col = next((c for c in knvv_df.columns if str(c).strip().upper() in ('SPART', 'DV')), None)
        kunnr_col = self._pick_best_kunnr_column(knvv_df, 'KNVV')
        if not vtweg_col or not spart_col or not kunnr_col:
            return df.iloc[0:0].copy(), f'{rule_code}: в KNVV нет KUNNR/VTWEG/SPART'
        vt = self._norm_knvv_so_code_series(knvv_df[vtweg_col])
        sp = self._norm_knvv_so_code_series(knvv_df[spart_col])
        cust = knvv_df[kunnr_col].apply(self._norm_customer_partner_key)
        known = cust.ne('')
        keys_0101 = set(cust[known & (vt == '01') & (sp == '01')])
        keys_0402 = set(cust[known & (vt == '04') & (sp == '02')])
        row_key = df[partner_col].apply(self._norm_customer_partner_key)
        keep = row_key.isin(keys_0101) & ~row_key.isin(keys_0402)
        print(
            f"      [FILTER] {rule_code}: KNVV {vtweg_col}/{spart_col} только 01/01, без 04/02 "
            f"-> {int(keep.sum()):,}/{len(df):,} (клиентов 01/01: {len(keys_0101):,}, 04/02: {len(keys_0402):,})"
        )
        return df.loc[keep].copy(), None

    def _apply_knvv_dm_sales_org_scope(self, df, rule_code, table_name):
        """dm_customer_sales_org scope: VTWEG=01 & SPART=01, exclude blocked OrBlk and KDGRP=ZIN.
        RCCONF_153.4 uses VTWEG=04 & SPART=02 per technical_definition (outside 01-01 dump).
        Всегда: SOrg./VKORG not in (3600, 3900)."""
        if df is None or df.empty:
            return df
        rule_code = str(rule_code or '').strip().upper()
        if str(table_name or '').strip().upper() != 'KNVV':
            return df
        # Сначала убрать запрещённые sales org — для любого правила KNVV
        df = self._filter_knvv_exclude_sorg(df, rule_code)
        if df is None or df.empty:
            return df
        before = len(df)
        if rule_code == 'RCCONF_153.4':
            vtweg_col = self._resolve_column_for_rule(df, 'VTWEG', 'KNVV')
            spart_col = self._resolve_column_for_rule(df, 'SPART', 'KNVV')
            if not vtweg_col or vtweg_col not in df.columns:
                vtweg_col = next((c for c in df.columns if str(c).strip().upper() in ('VTWEG', 'DCHL', 'DISTRCHANNEL', 'DISTR_CHANNEL')), None)
            if not spart_col or spart_col not in df.columns:
                spart_col = next((c for c in df.columns if str(c).strip().upper() in ('SPART', 'DV', 'DIVISION')), None)
            if not vtweg_col or not spart_col or vtweg_col not in df.columns or spart_col not in df.columns:
                print(f'      [WARN] {rule_code}: VTWEG/SPART (DChl/Dv) не найдены в KNVV. Колонки: {list(df.columns)[:25]}')
                return df.iloc[0:0].copy()
            vt = self._norm_knvv_so_code_series(df[vtweg_col])
            sp = self._norm_knvv_so_code_series(df[spart_col])
            scoped = df.loc[(vt == '04') & (sp == '02')].copy()
            print(f"      [FILTER] {rule_code} scope: {vtweg_col}='04' AND {spart_col}='02' -> {len(scoped):,} из {before:,}")
            if scoped.empty:
                pairs = pd.DataFrame({'_vt': vt, '_sp': sp}).value_counts().head(12)
                print(f"      [INFO] {rule_code}: нет строк 04-02. Топ пар {vtweg_col}/{spart_col}: {pairs.to_dict()}")
            return scoped
        if rule_code not in self.KNVV_DM_SALES_ORG_SCOPE_RULES:
            return df
        mask = pd.Series(True, index=df.index)
        vtweg_col = self._resolve_column_for_rule(df, 'VTWEG', 'KNVV')
        spart_col = self._resolve_column_for_rule(df, 'SPART', 'KNVV')
        if vtweg_col and spart_col and vtweg_col in df.columns and (spart_col in df.columns):
            vt = self._norm_knvv_so_code_series(df[vtweg_col])
            sp = self._norm_knvv_so_code_series(df[spart_col])
            mask = mask & (vt == '01') & (sp == '01')
            after = int(mask.sum())
            print(f"      [FILTER] {rule_code} scope: VTWEG='01' AND SPART='01' -> {after:,} из {before:,}")
            before = after
        else:
            print(f'      [WARN] {rule_code}: VTWEG/SPART не найдены в KNVV — scope 01-01 не применён')
        kdgrp_col = self._resolve_column_for_rule(df, 'KDGRP', 'KNVV')
        if not kdgrp_col or kdgrp_col not in df.columns:
            kdgrp_col = next((c for c in df.columns if str(c).strip().upper() in ('CGRP', 'KDGRP')), None)
        if kdgrp_col and kdgrp_col in df.columns:
            before_kd = int(mask.sum())
            kd = df[kdgrp_col].astype(str).str.strip().str.upper()
            mask = mask & (kd != 'ZIN')
            after = int(mask.sum())
            if before_kd != after:
                print(f"      [FILTER] {rule_code} exclude KDGRP='ZIN' -> {after:,} из {before_kd:,}")
        aufsd_col = self._resolve_column_for_rule(df, 'AUFSD', 'KNVV')
        if not aufsd_col or aufsd_col not in df.columns:
            aufsd_col = next((c for c in df.columns if str(c).strip().upper() in ('ORBLK', 'AUFSD')), None)
        if aufsd_col and aufsd_col in df.columns:
            before_au = int(mask.sum())
            au = df[aufsd_col].astype(str).str.strip().str.upper()
            mask = mask & (~au.isin(self.KNVV_ORDER_BLOCK_BLOCKED))
            after = int(mask.sum())
            if before_au != after:
                blocked = sorted(self.KNVV_ORDER_BLOCK_BLOCKED)
                print(f"      [FILTER] {rule_code} exclude order_block in {blocked} -> {after:,} из {before_au:,}")
        return df.loc[mask].copy()

    def _partner_code_filled_mask(self, series):
        if series is None:
            return pd.Series(dtype=bool)
        s = series.astype(str).str.strip()
        s_for_zero = s.str.replace(',', '.', regex=False)
        zeroish = s_for_zero.str.match('^-?0+(?:[.][0]+)?$', na=False)
        return series.notna() & (s != '') & ~s.str.lower().isin(['none', 'null', 'nan', 'na']) & ~zeroish

    def _find_order_block_column(self, df):
        if df is None or df.empty:
            return None
        for c in df.columns:
            cl = str(c).strip().lower()
            if cl in ('order_block_code', 'central_order_block_code', 'aufsd', 'orblk'):
                return c
        return None

    def _add_order_block_code_from_kna1_customer(self, df, table_name, rule_code, join_col=None):
        try:
            if df is None or df.empty:
                return df
            if self._find_order_block_column(df):
                return df
            if not join_col:
                join_col = self._pick_best_kunnr_column(df, table_name)
            if not join_col:
                print(f'      [WARN] {rule_code}: не найден ключ клиента для JOIN KNA1.AUFSD')
                return df
            lookup = self._build_kna1_aufsd_lookup(force_reload=False)
            if lookup is None or lookup.empty:
                print(f'      [WARN] {rule_code}: справочник KNA1 AUFSD пуст, order_block_code не добавлен')
                return df
            out = df.copy()
            out['_join_key'] = out[join_col].apply(self._norm_customer_partner_key)
            out = out.merge(lookup, on='_join_key', how='left')
            out['central_order_block_code'] = out['order_block_code']
            out = out.drop(columns=['_join_key'], errors='ignore')
            filled = int(out['order_block_code'].astype(str).str.strip().ne('').sum())
            print(f'      [JOIN] {rule_code}: order_block_code из KNA1.AUFSD по {table_name}.{join_col} (заполнено {filled:,}/{len(out):,})')
            return out
        except Exception as e:
            print(f'      [WARN] Ошибка добавления order_block_code из KNA1 для {rule_code}: {e}')
            return df

    def _build_kna1_aufsd_lookup(self, force_reload: bool=False):
        """Кэш: _join_key → order_block_code (KNA1.AUFSD), один раз на прогон."""
        cache_key = '_kna1_aufsd_lookup_df'
        if not force_reload and getattr(self, cache_key, None) is not None:
            return getattr(self, cache_key)
        kna1_df = self._get_table_for_rules('KNA1')
        if kna1_df is None or kna1_df.empty:
            try:
                self.memory_manager.load_selected_tables_to_ram(['KNA1'], add_reference_tables=False)
                kna1_df = self._get_table_for_rules('KNA1')
            except Exception:
                kna1_df = None
        if kna1_df is None or kna1_df.empty:
            try:
                conn = connect_sqlite(self.db_path)
                kna1_df = pd.read_sql_query('SELECT * FROM "KNA1"', conn)
                conn.close()
                if kna1_df is not None and not kna1_df.empty:
                    kna1_df = self._apply_rule_time_column_map(kna1_df.copy(), 'KNA1')
            except Exception:
                kna1_df = None
        lookup = pd.DataFrame(columns=['_join_key', 'order_block_code'])
        if kna1_df is None or kna1_df.empty:
            setattr(self, cache_key, lookup)
            return lookup
        kunnr_col = self._pick_best_kunnr_column(kna1_df, 'KNA1')
        aufsd_col = self._resolve_column_for_rule(kna1_df, 'AUFSD', 'KNA1') or self._resolve_column_for_rule(kna1_df, 'central_order_block_code', 'KNA1')
        if not aufsd_col:
            aufsd_col = next((c for c in kna1_df.columns if str(c).strip().upper() in ('AUFSD', 'ORBLK')), None)
        if not kunnr_col or not aufsd_col:
            setattr(self, cache_key, lookup)
            return lookup
        kna1_join = kna1_df[[kunnr_col, aufsd_col]].copy()
        kna1_join['_join_key'] = kna1_join[kunnr_col].apply(self._norm_customer_partner_key)
        kna1_join = kna1_join[['_join_key', aufsd_col]].drop_duplicates(subset=['_join_key'], keep='first')
        kna1_join = kna1_join.rename(columns={aufsd_col: 'order_block_code'})
        setattr(self, cache_key, kna1_join)
        print(f'      [CACHE] KNA1 AUFSD lookup: {len(kna1_join):,} keys (из [{aufsd_col}])')
        return kna1_join

    def _knvp_sales_org_scope_mask(self, df, vtweg_col, spart_col):
        if df is None or df.empty or not vtweg_col or not spart_col:
            return pd.Series(False, index=df.index if df is not None else [])
        if vtweg_col not in df.columns or spart_col not in df.columns:
            return pd.Series(False, index=df.index)
        vt = self._norm_knvv_so_code_series(df[vtweg_col])
        sp = self._norm_knvv_so_code_series(df[spart_col])
        return ((vt == '01') & (sp == '01')) | ((vt == '04') & (sp == '02'))

    def _get_knvv_kvgr4_scoped(self, rule_code):
        """KNVV rows in SO 01-01/04-02 with KUNNR key + normalized KVGR4."""
        knvv_df = self._get_table_for_rules('KNVV')
        if knvv_df is None or knvv_df.empty:
            try:
                self.memory_manager.load_selected_tables_to_ram(['KNVV'], add_reference_tables=False)
                knvv_df = self._get_table_for_rules('KNVV')
            except Exception:
                knvv_df = None
        if knvv_df is None or knvv_df.empty:
            print(f'      [WARN] {rule_code}: KNVV пуста — KVGR4/indirect не определены')
            return pd.DataFrame(columns=['_cust_key', 'KVGR4'])
        vtweg_col = self._resolve_column_for_rule(knvv_df, 'VTWEG', 'KNVV')
        spart_col = self._resolve_column_for_rule(knvv_df, 'SPART', 'KNVV')
        kvgr4_col = self._resolve_column_for_rule(knvv_df, 'KVGR4', 'KNVV') or next(
            (c for c in knvv_df.columns if str(c).strip().upper() in ('GRP4', 'KVGR4', 'CUSTOMER_GROUP_4_CODE')),
            None,
        )
        kunnr_col = self._pick_best_kunnr_column(knvv_df, 'KNVV')
        if not kunnr_col or not kvgr4_col:
            print(f'      [WARN] {rule_code}: в KNVV не найдены Customer/KVGR4')
            return pd.DataFrame(columns=['_cust_key', 'KVGR4'])
        so_mask = self._knvp_sales_org_scope_mask(knvv_df, vtweg_col, spart_col)
        out = knvv_df.loc[so_mask, [kunnr_col, kvgr4_col]].copy()
        out['_cust_key'] = out[kunnr_col].apply(self._norm_customer_partner_key)
        out['KVGR4'] = out[kvgr4_col].astype(str).str.strip().str.upper()
        out.loc[out['KVGR4'].isin({'', 'NONE', 'NULL', 'NAN', 'NA', '-', '.'}), 'KVGR4'] = ''
        out = out[out['_cust_key'] != '']
        # Prefer IN when customer has several SO rows
        out['_pref'] = (out['KVGR4'] == 'IN').astype(int)
        out = out.sort_values(['_cust_key', '_pref'], ascending=[True, False])
        out = out.drop_duplicates(subset=['_cust_key'], keep='first')
        return out[['_cust_key', 'KVGR4']]

    def _get_knvv_indirect_customer_keys(self, rule_code):
        scoped = self._get_knvv_kvgr4_scoped(rule_code)
        if scoped is None or scoped.empty:
            return set()
        keys = scoped.loc[scoped['KVGR4'] == 'IN', '_cust_key']
        return set(keys[keys != ''])

    def _attach_149_2_indirect_export_columns(self, error_df, rule_code=None):
        """Reflect customer_group_4_code='IN' (KVGR4) in RCCOMP_149.2 error file."""
        if error_df is None or error_df.empty:
            return error_df
        out = error_df.copy()
        lookup = self._get_knvv_kvgr4_scoped(rule_code or 'RCCOMP_149.2')
        cust_col = self._pick_best_kunnr_column(out, 'KNVP') or next(
            (c for c in out.columns if str(c).strip().upper() in ('KUNNR', 'CUSTOMER', 'CUSTOMER_1')),
            None,
        )
        if cust_col and lookup is not None and (not lookup.empty):
            out['_cust_key'] = out[cust_col].apply(self._norm_customer_partner_key)
            out = out.merge(lookup, on='_cust_key', how='left', suffixes=('', '_knvv'))
            if 'KVGR4_knvv' in out.columns:
                if 'KVGR4' not in out.columns:
                    out['KVGR4'] = out['KVGR4_knvv']
                else:
                    empty = out['KVGR4'].isna() | (out['KVGR4'].astype(str).str.strip() == '')
                    out.loc[empty, 'KVGR4'] = out.loc[empty, 'KVGR4_knvv']
                out = out.drop(columns=['KVGR4_knvv'], errors='ignore')
            out = out.drop(columns=['_cust_key'], errors='ignore')
        if 'KVGR4' not in out.columns:
            out['KVGR4'] = 'IN'
        else:
            empty = out['KVGR4'].isna() | (out['KVGR4'].astype(str).str.strip() == '')
            out.loc[empty, 'KVGR4'] = 'IN'
        out['customer_group_4_code'] = out['KVGR4']
        out['KVGR4_SOURCE'] = 'KNVV'
        out['RULE_SCOPE'] = "only KTOKD=9038 + KNVV.KVGR4='IN' (indirect), SO 01-01/04-02"
        out = self._place_column_after(out, 'KVGR4', ('KTOKD', 'KTOKD_SOURCE', 'Customer', 'KUNNR', 'CUSTOMER'))
        out = self._place_column_after(out, 'customer_group_4_code', ('KVGR4',))
        out = self._place_column_after(out, 'KVGR4_SOURCE', ('customer_group_4_code', 'KVGR4'))
        out = self._place_column_after(out, 'RULE_SCOPE', ('KVGR4_SOURCE', 'KTOKD_SOURCE', 'KTOKD'))
        filled = int((out['KVGR4'].astype(str).str.strip().str.upper() == 'IN').sum())
        print(f"      [EXPORT] {rule_code}: в ошибках отражён customer_group_4_code/KVGR4='IN' — {filled:,}/{len(out):,} строк")
        return out

    def _normalize_parvw_for_149(self, value) -> str:
        """Map SAP DE partner-function codes to EN aliases used in RCCOMP_149 rules."""
        if value is None or (isinstance(value, float) and pd.isna(value)):
            return ''
        s = str(value).strip().upper()
        if not s or s in {'NONE', 'NULL', 'NAN', 'NA', '-', '.'}:
            return ''
        return self.RCCOMP_149_PARVW_ALIASES.get(s, s)

    def _normalize_parvw_series_for_149(self, series: pd.Series) -> pd.Series:
        # category→object: иначе DE→EN может дать NaN в старых pandas
        return series.astype(object).map(self._normalize_parvw_for_149)

    def _iter_149_partner_code_candidate_cols(self, df) -> list:
        """KUNN2 often all-zero while ParC/Customer_1 hold the real partner — collect all candidates."""
        if df is None or df.empty:
            return []
        names = ('KUNN2', 'ParC', 'Customer_1', 'partner_code', 'Part', 'Counterparty', 'Partner', 'Cust.')
        seen = set()
        out = []
        for name in names:
            col = self._resolve_column_for_rule(df, name, 'KNVP')
            if not col or col not in df.columns:
                col = next((c for c in df.columns if str(c).strip().upper() == str(name).strip().upper()), None)
            if not col or col not in df.columns:
                continue
            key = str(col)
            if key in seen:
                continue
            seen.add(key)
            out.append(col)
        return out

    def _coalesce_partner_code_for_149(self, df, rule_code=None):
        """
        Build effective partner_code: first non-zero among KUNN2 / ParC / Customer_1 / …
        Dump often has KUNN2=0 for every row while ParC has the real partner → without
        coalesce RCCOMP_149.1 fails 100%.
        Returns (series, primary_col_name_for_export).
        """
        cols = self._iter_149_partner_code_candidate_cols(df)
        if not cols:
            return (None, None)
        stats = []
        for c in cols:
            n_filled = int(self._partner_code_filled_mask(df[c]).sum())
            stats.append((n_filled, c))
        stats.sort(key=lambda x: -x[0])
        if rule_code:
            detail = ', '.join((f'{c}={n_filled:,}' for n_filled, c in stats))
            print(f'      [DIAG] {rule_code} partner_code fill (!=0): {detail}')
        result = pd.Series(pd.NA, index=df.index, dtype='object')
        covered = pd.Series(False, index=df.index)
        for _n, c in stats:
            m = self._partner_code_filled_mask(df[c]) & ~covered
            if not m.any():
                continue
            result.loc[m] = df.loc[m, c].astype(object).to_numpy()
            covered |= m
        primary = stats[0][1]
        n_eff = int(self._partner_code_filled_mask(result).sum())
        if rule_code:
            print(f'      [DIAG] {rule_code} partner_code after coalesce: filled {n_eff:,}/{len(df):,} (primary export col: {primary})')
        return (result, primary)

    def _rcccomp_149_scope_criteria_short(self, rule_code):
        only = ','.join(sorted(self.RCCOMP_149_ACCOUNT_GROUP_ONLY))
        base = f"KNVP SO 01-01/04-02, только KTOKD={only} (не {only} — skip), без order block"
        if str(rule_code or '').strip().upper() == 'RCCOMP_149.2':
            return f"{base}, KVGR4='IN' (indirect)"
        return base

    def _rcccomp_149_scope_skip_message(self, rule_code, total_customers, n_skip_not_9038=0, n_skip_blocked=0, n_indirect=None, n_9038=0):
        criteria = self._rcccomp_149_scope_criteria_short(rule_code)
        only = ','.join(sorted(self.RCCOMP_149_ACCOUNT_GROUP_ONLY))
        parts = [f'проверяется: {criteria}', f'подходящих: 0 из {int(total_customers):,}']
        breakdown = []
        if n_9038:
            breakdown.append(f'KTOKD={only}: {n_9038:,}')
        if n_skip_not_9038:
            breakdown.append(f'не {only} (skip/забить): {n_skip_not_9038:,}')
        if n_skip_blocked:
            breakdown.append(f'order block: {n_skip_blocked:,}')
        if n_indirect is not None and n_indirect == 0:
            breakdown.append("нет indirect (KVGR4='IN')")
        if breakdown:
            parts.append('в выборке: ' + ', '.join(breakdown))
        return f"{rule_code}: " + '; '.join(parts)

    def _process_rcccomp_149_knvp(self, rule_code, df, table_name, rule, validator, matched_column, column_to_check, save_result, timestamp):
        rule_code = str(rule_code or '').strip().upper()
        kunnr_col = self._pick_best_kunnr_column(df, table_name)
        if not kunnr_col:
            self._log_skipped_rule(rule, table_name, f'{rule_code}: не найден ключ клиента (KUNNR/Customer)', timestamp)
            return (0, 0)
        parvw_col = self._resolve_column_for_rule(df, 'PARVW', 'KNVP') or matched_column
        if not parvw_col or parvw_col not in df.columns:
            self._log_skipped_rule(rule, table_name, f'{rule_code}: не найдены колонки partner function ({parvw_col})', timestamp)
            return (0, 0)
        df_work = df.copy()
        before_rows = len(df_work)
        vtweg_col = self._resolve_column_for_rule(df_work, 'VTWEG', 'KNVP')
        spart_col = self._resolve_column_for_rule(df_work, 'SPART', 'KNVP')
        if vtweg_col and spart_col and vtweg_col in df_work.columns and (spart_col in df_work.columns):
            so_mask = self._knvp_sales_org_scope_mask(df_work, vtweg_col, spart_col)
            df_work = df_work.loc[so_mask].copy()
            n_cust = df_work[kunnr_col].apply(self._norm_customer_partner_key).nunique()
            print(f"      [FILTER] {rule_code} KNVP SO scope (01-01 or 04-02) -> {len(df_work):,} строк, {n_cust:,} клиентов из {before_rows:,} строк")
        if df_work.empty:
            self._log_skipped_rule(rule, table_name, f"{rule_code}: нет строк KNVP в SO 01-01/04-02 (проверяется: {self._rcccomp_149_scope_criteria_short(rule_code)})", timestamp)
            return (0, 0)
        # Completeness по PARVW only — KUNN2/partner_code не участвует в проверке
        df_work = self._add_account_group_code_from_kna1(df_work, table_name, rule_code)
        ag_col = self._find_account_group_column(df_work)
        df_work = self._add_order_block_code_from_kna1_customer(df_work, table_name, rule_code, kunnr_col)
        ob_col = self._find_order_block_column(df_work)
        if not ag_col or not ob_col:
            self._log_skipped_rule(rule, table_name, f'{rule_code}: не удалось получить account_group_code / order_block_code из KNA1', timestamp)
            return (0, 0)
        from utils.sap_account_keys import norm_sap_account_group
        df_work['_cust_key'] = df_work[kunnr_col].apply(self._norm_customer_partner_key)
        cust_df = df_work.drop_duplicates(subset=['_cust_key'], keep='first').set_index('_cust_key', drop=False)
        ag_norm = cust_df[ag_col].apply(norm_sap_account_group)
        ob_norm = cust_df[ob_col].astype(str).str.strip().str.upper()
        is_9038 = ag_norm.isin(self.RCCOMP_149_ACCOUNT_GROUP_ONLY)
        not_blocked = ~ob_norm.isin(self.RCCOMP_149_ORDER_BLOCK_SKIP)
        # «если не 9038 — забить» → оцениваем только 9038
        eval_scope = is_9038 & not_blocked
        n_9038 = int(is_9038.sum())
        n_skip_not_9038 = int((~is_9038).sum())
        n_skip_blocked = int((is_9038 & ~not_blocked).sum())
        only = ','.join(sorted(self.RCCOMP_149_ACCOUNT_GROUP_ONLY))
        print(f"      [FILTER] {rule_code}: только KTOKD={only} -> в scope {n_9038:,}; не {only} (забить/skip): {n_skip_not_9038:,} (колонка: {ag_col})")
        if n_skip_blocked:
            print(f"      [FILTER] {rule_code}: blocked order_block -> ещё пропущено {n_skip_blocked:,} клиентов")
        scope_desc = f"уникальные клиенты KNVP в SO 01-01/04-02, только KTOKD={only}, без blocked order_block"
        if rule_code == 'RCCOMP_149.2':
            in_keys = self._get_knvv_indirect_customer_keys(rule_code)
            if not in_keys:
                self._log_skipped_rule(rule, table_name, self._rcccomp_149_scope_skip_message(rule_code, len(cust_df), n_skip_not_9038, n_skip_blocked, n_indirect=0, n_9038=n_9038), timestamp)
                return (0, 0)
            eval_scope = eval_scope & cust_df['_cust_key'].isin(in_keys)
            scope_desc = f"indirect (KVGR4='IN'), SO 01-01/04-02, только KTOKD={only}"
        eval_keys = set(cust_df.index[eval_scope])
        n_customers = len(eval_keys)
        print(f'      [FILTER] {rule_code} клиентов в scope: {n_customers:,} ({scope_desc})')
        if n_customers == 0:
            n_indirect = len(in_keys) if rule_code == 'RCCOMP_149.2' else None
            self._log_skipped_rule(rule, table_name, self._rcccomp_149_scope_skip_message(rule_code, len(cust_df), n_skip_not_9038, n_skip_blocked, n_indirect=n_indirect, n_9038=n_9038), timestamp)
            return (0, 0)
        # Все строки KNVP по клиентам scope — дубли по Customer НЕ удаляем
        df_scoped = df_work[df_work['_cust_key'].isin(eval_keys)].copy()
        total_rows = len(df_scoped)
        print(f'      [FILTER] {rule_code} «Всего записей» = {total_rows:,} строк KNVP (без дедупа по Customer; клиентов: {n_customers:,})')
        # DE→EN замена PARVW и при проверке, и в файле ошибок (AG→SP, WE→SH, RG→PY, RE→BP)
        alias_note = ', '.join((f'{k}->{v}' for k, v in sorted(self.RCCOMP_149_PARVW_ALIASES.items())))
        df_scoped[parvw_col] = self._normalize_parvw_series_for_149(df_scoped[parvw_col])
        df_scoped['_parvw_u'] = df_scoped[parvw_col].astype(object)
        print(f'      [MAP] {rule_code} PARVW заменены на EN: {alias_note} (проверка только PARVW, без KUNN2)')
        try:
            top_pf = df_scoped['_parvw_u'].astype(str).value_counts().head(12)
            print(f'      [DIAG] {rule_code} top PARVW(EN): ' + ', '.join((f'{k}={int(v):,}' for k, v in top_pf.items())))
        except Exception:
            pass
        if rule_code == 'RCCOMP_149.1':
            required = sorted(self.RCCOMP_149_1_REQUIRED_PF)
            # EXISTS: хотя бы один PARVW из списка (не полный набор)
            ok_keys = set(df_scoped.loc[df_scoped['_parvw_u'].isin(self.RCCOMP_149_1_REQUIRED_PF), '_cust_key'])
            error_keys = eval_keys - ok_keys
            n_ok_cust = len(ok_keys & eval_keys)
            for pf in required:
                n_pf = int(df_scoped.loc[df_scoped['_parvw_u'] == pf, '_cust_key'].nunique())
                print(f'      [DIAG] {rule_code} клиентов с PARVW={pf}: {n_pf:,}/{n_customers:,}')
            print(f'      [DIAG] {rule_code} клиентов OK (EXISTS any of {", ".join(required)}): {n_ok_cust:,}/{n_customers:,}')
            error_description = (
                f'Completeness: missing Partner Function PARVW — need EXISTS at least one of '
                f'{", ".join(required)} (SO 01-01/04-02). KUNN2 not checked. '
                f'PARVW DE→EN: {alias_note}; YR/ZY as-is.'
            )
        else:
            # 149.2: та же EXISTS-логика, что 149.1, но один код ZW (scope уже KVGR4='IN')
            required_zw = sorted(self.RCCOMP_149_2_REQUIRED_PF)
            zw_ok = set(df_scoped.loc[df_scoped['_parvw_u'].isin(self.RCCOMP_149_2_REQUIRED_PF), '_cust_key'])
            error_keys = eval_keys - zw_ok
            n_ok_cust = len(zw_ok & eval_keys)
            print(f'      [DIAG] {rule_code} клиентов OK (EXISTS PARVW in {", ".join(required_zw)}): {n_ok_cust:,}/{n_customers:,}')
            error_description = (
                f"Completeness: indirect (KVGR4='IN') — need EXISTS PARVW in {', '.join(required_zw)} "
                f"(SO 01-01/04-02). Same EXISTS logic as 149.1. KUNN2 not checked. "
                f"PARVW DE→EN: {alias_note}."
            )
        # В ошибки — ВСЕ строки клиентов с нарушением (без head(1) / drop_duplicates по Customer)
        error_mask = df_scoped['_cust_key'].isin(error_keys) if error_keys else pd.Series(False, index=df_scoped.index)
        error_mask = self._forgive_customer_error_mask(rule_code, df_scoped, error_mask)
        error_count = int(error_mask.sum())
        print(f'      [FILTER] {rule_code} ошибок: {error_count:,} строк ({len(error_keys):,} клиентов)')
        error_df = validator._prepare_error_dataframe(df_scoped, error_mask, 'COMPLETENESS', error_description) if error_count > 0 else None
        if error_df is not None and (not error_df.empty):
            error_df = error_df.drop(columns=['_parvw_u', '_cust_key', '_partner_code_149'], errors='ignore')
            error_df = self._attach_kna1_ktokd_export_columns(error_df, rule_code)
            if rule_code == 'RCCOMP_149.2':
                error_df = self._attach_149_2_indirect_export_columns(error_df, rule_code)
        is_suspicious = self._check_if_suspicious(rule_code, error_count, total_rows)
        if save_result:
            rule_info = {'rule_code': rule_code, 'rule_description': rule.get('rule_description', 'Unknown rule'), 'quality_category': rule.get('quality_category', 'Unknown'), 'table_name': table_name, 'original_column': column_to_check, 'matched_column': matched_column}
            if self._parallel_lock:
                with self._parallel_lock:
                    self._save_rule_result(rule_info, total_rows, error_count, 0, timestamp, is_suspicious)
                    self._save_rule_error_with_limit(rule_code, table_name, error_df, error_count, is_suspicious, total_rows=total_rows)
            else:
                self._save_rule_result(rule_info, total_rows, error_count, 0, timestamp, is_suspicious)
                self._save_rule_error_with_limit(rule_code, table_name, error_df, error_count, is_suspicious, total_rows=total_rows)
        elif error_df is not None and (not error_df.empty):
            if self._parallel_lock:
                with self._parallel_lock:
                    self._save_rule_error_with_limit(rule_code, table_name, error_df, error_count, is_suspicious, total_rows=total_rows)
            else:
                self._save_rule_error_with_limit(rule_code, table_name, error_df, error_count, is_suspicious, total_rows=total_rows)
        return (error_count, total_rows)

    def _expand_ausp_for_load(self, table_names):
        if not table_names:
            return table_names
        ausp_derived = set(self.AUSP_TABLE_GROUP)
        out = []
        needs_ausp = False
        needs_ausp_equipment = False
        needs_bpp_dump = False
        from utils.material_rule_evaluator import MATERIAL_BPP_AUSP_TABLE, is_material_bpp_ausp_table
        for t in table_names:
            tu = str(t or '').strip().upper()
            if is_material_bpp_ausp_table(tu):
                needs_bpp_dump = True
                out.append(MATERIAL_BPP_AUSP_TABLE)
            elif tu == 'AUSP' or tu in ausp_derived:
                needs_ausp = True
                if tu in ausp_derived:
                    out.append(t)
            elif tu == self.AUSP_EQUIPMENT_TABLE:
                needs_ausp_equipment = True
                out.append(t)
            else:
                out.append(t)
        if needs_ausp and 'AUSP' not in out and self.load_profile != 'material':
            out.append('AUSP')
        if needs_ausp_equipment and self.AUSP_EQUIPMENT_TABLE not in [str(x).strip().upper() for x in out]:
            out.append(self.AUSP_EQUIPMENT_TABLE)
        if self.load_profile == 'material' and (needs_ausp or needs_ausp_equipment or needs_bpp_dump):
            if 'CABN' not in [str(x).strip().upper() for x in out]:
                out.append('CABN')
            for extra in ('CAWN_M', 'CAWNT_M', 'ZMDM_BPP_CODET', 'ZMDM_BPP_CODE', 'CAWN', 'CAWNT', 'ZMDM_BP_CODE', 'ZMDM_PACK_CODE', 'MARM'):
                if extra not in [str(x).strip().upper() for x in out]:
                    out.append(extra)
        if needs_ausp and self.load_profile != 'material':
            if 'BUT000' not in [str(x).strip().upper() for x in out]:
                out.append('BUT000')
            if 'KNA1' not in [str(x).strip().upper() for x in out]:
                out.append('KNA1')
        if self.load_profile != 'material' and any(
            str(t).strip().upper() in self.EQUIPMENT_TABLES for t in out
        ):
            for extra in ('V_EQUI', 'JEST', 'AUSP_EQUIPMENT', 'TJ30T', 'INOB', 'KNA1', 'MAKT'):
                if extra not in [str(x).strip().upper() for x in out]:
                    out.append(extra)
        if any(str(t).strip().upper() in ('MARC', 'MARA', 'MVKE') for t in out):
            for extra in ('MARA', 'MAKT', 'MARM'):
                if extra not in [str(x).strip().upper() for x in out]:
                    out.append(extra)
        rule_extras = {
            'RCCONF_388.3': ('MAKT',),
            'RCCONF_143.7': ('TVBVK',),
            'RCCONF_119.2': ('KNVV',),
            'RPCOMP_15.1': ('MAKT',),
            'RPCOMP_161.3': ('MAKT', 'MVKE', 'AUSP', 'CABN'),
            'RPCOMP_166.1': ('MAKT',),
            'RPCOMP_196.1': ('MAKT',),
            'RPCOMP_253.1': ('MAKT',),
            'RPCOMP_293.1': ('MAKT',),
            'RPCOMP_324.1': ('MAKT',),
            'RPCOMP_325.1': ('MAKT',),
            'RPCOMP_371.1': ('MAKT',),
            'RPCOMP_6.1': ('MAKT',),
            'RPCOMP_77.1': ('MAKT',),
            'RPCONF_15.1': ('MAKT', 'MARM'),
            'RPCONF_161.4': ('MAKT', 'MVKE', 'AUSP', 'CABN'),
            'RPCONF_166.1': ('MAKT',),
            'RPCONF_196.10': ('MAKT',),
            'RPCONF_196.11': ('MAKT',),
            'RPCONF_196.12': ('MAKT',),
            'RPCONF_196.13': ('MAKT', 'MVKE'),
            'RPCONF_196.16': ('MAKT', 'MVKE'),
            'RPCONF_253.16': ('MAKT',),
            'RPCONF_253.17': ('MAKT',),
            'RPCONF_293.1': ('MAKT', 'MARM'),
            'RPCONF_371.5': ('MAKT',),
            'RPCONF_6.2': ('MAKT',),
            'RPCONF_77.1': ('MAKT', 'AUSP', 'CABN'),
            'RPCONF_160.4': ('MARA', 'MAKT'),
            'RPCONF_284.1': ('MARA', 'MAKT'),
            'RPCONF_284.2': ('MARA', 'MAKT'),
            'RPCOMP_148.1': ('MARA',),
            'RPCOMP_284.1': ('MARA', 'MAKT'),
            'RPCOMP_288.1': ('MARA', 'MAKT'),
            'RPCOMP_149.1': ('MARA', 'MAKT'),
            'RPCOMP_153.1': ('MARA', 'MAKT'),
            'RPCOMP_199.1': ('MARA', 'MAKT'),
            'RPCOMP_252.1': ('MARA', 'MAKT'),
            'RPCOMP_262.1': ('MARA',),
            'RPCOMP_263.1': ('MARA',),
            'RPCOMP_264.1': ('MARA',),
            'RPCOMP_290.1': ('MARA',),
            'RPCOMP_30.1': ('MARA',),
            'RPCOMP_65.1': ('MARA',),
            'RPCONF_199.6': ('MARA', 'MAKT'),
            'RPCONF_199.7': ('MARA', 'MAKT'),
            'RPCONF_199.8': ('MARA', 'MAKT'),
            'RPCONF_199.9': ('MARA', 'MAKT'),
            'RPCONF_290.1': ('MARA',),
            'RPCONF_153.2': ('MARA', 'MAKT'),
            'RPCONF_153.3': ('MARA', 'MAKT'),
            'RPCONF_153.4': ('MARA', 'MAKT', 'AUSP', 'CABN'),
            'RPCONF_252.1': ('MARA', 'MAKT', 'AUSP', 'CABN'),
            'RPCONF_262.5': ('MARA', 'MAKT'),
            'RPCONF_262.6': ('MARA', 'MAKT'),
            'RPCONF_263.5': ('MARA', 'MAKT'),
            'RPCONF_263.6': ('MARA', 'MAKT'),
            'RPCONF_264.6': ('MARA', 'MAKT'),
            'RPCONF_290.3': ('MARA', 'MAKT'),
            'RPCONF_290.4': ('MARA', 'MAKT'),
            'RPCONF_30.4': ('MARA', 'MAKT'),
            'RPCONF_30.5': ('MARA', 'MAKT'),
            'RPCONF_30.6': ('MARA', 'MAKT', 'AUSP', 'CABN'),
            'RPCONF_65.2': ('MARA', 'MAKT'),
            'RPCONF_65.3': ('MARA', 'MAKT'),
            'RCCOMP_375.1': ('AUSP', 'AUSP_577', 'AUSP577', 'BUT020'),
            'RCCONF_39.3': ('BUT020',),
            'RCCONF_39.5': ('BUT020',),
            'RPCOMP_53.1': ('MARA', 'CABN'),
            'RPCONF_53.1': ('MARA', 'CABN', 'CAWN_M', 'CAWNT_M'),
            'RPCONF_53.2': ('MARA', 'CABN', 'MVKE', 'ZMDM_BP_CODE', 'ZMDM_PACK_CODE'),
        }
        rules_by_key = {
            str(k).strip().upper(): v
            for k, v in (getattr(self, '_rules_cache', None) or self.load_configuration() or {}).items()
        }
        present = {str(x).strip().upper() for x in out}
        for table in list(out):
            for rule in rules_by_key.get(str(table).strip().upper(), []) or []:
                for extra in rule_extras.get(str(rule.get('rule_code') or '').strip(), ()):
                    key = str(extra).strip().upper()
                    if key not in present:
                        if self.load_profile == 'material' and key in {'AUSP', self.AUSP_EQUIPMENT_TABLE}:
                            present.add(key)
                            continue
                        out.append(extra)
                        present.add(key)
        kna1_dependent = {'BUT0BK', 'BUT051', 'KNB1', 'KNVV', 'KNVP', 'KNVH', 'ADR2', 'ADR6', 'ADRC', 'BUT050', 'LOTGC_ADR', '/LOT/GC_ADR', 'LOT_GC_ADR'}
        if any((str(t).strip().upper() in kna1_dependent or str(t).strip().upper().replace('/', '').replace('_', '') == 'LOTGCADR' for t in out)) and 'KNA1' not in out:
            out.append('KNA1')
        if any((str(t).strip().upper().replace('/', '').replace('_', '') == 'LOTGCADR' for t in out)) and 'BUT020' not in out:
            out.append('BUT020')
        if any(str(t).strip().upper() in ('ADRC', 'ADR2', 'ADR6') for t in out):
            for extra in ('BUT020', 'KNVV'):
                if extra not in [str(x).strip().upper() for x in out]:
                    out.append(extra)
        if 'KNA1' in out and 'ZW2_CMDEMAND' not in out:
            out.append('ZW2_CMDEMAND')
        seen = set()
        deduped = []
        for t in out:
            key = str(t).strip().upper()
            if key not in seen:
                seen.add(key)
                deduped.append(t)
        return deduped

    def get_table_rules(self, table_name: str):
        rules_config = self.load_configuration()
        if table_name in rules_config:
            rules = list(rules_config[table_name])
            if table_name in self.DFKKBPTAXNUM_ALIASES and table_name != 'DFKKBPTAXNUM1':
                have = {str(r.get('rule_code') or '').strip() for r in rules}
                for shared in rules_config.get('DFKKBPTAXNUM1', []):
                    code = str(shared.get('rule_code') or '').strip()
                    if code in self.DFKKBPTAXNUM_SHARED_RULE_CODES and code not in have:
                        rules.append(shared)
                        have.add(code)
            return rules
        if table_name == 'DFKKBPTAXNUM':
            combined = []
            for alias in self.DFKKBPTAXNUM_ALIASES:
                combined.extend(rules_config.get(alias, []))
            return combined
        if table_name == 'AUSP':
            direct = rules_config.get('AUSP', [])
            if direct:
                return direct
            combined = []
            for t in self.AUSP_TABLE_GROUP:
                combined.extend(rules_config.get(t, []))
            return combined if combined else []
        print(f"\n[ERROR] Таблица '{table_name}' не найдена в конфигурации")
        return []

    def _get_validator_for_rule(self, rule_description, quality_category, rule_info):
        rule_desc_lower = rule_description.lower()
        rule_code_raw = str(rule_info.get('rule_code', ''))
        rule_code = re.sub('[^A-Za-z0-9._-]', '', rule_code_raw).upper()
        qc = str(quality_category or '').strip().lower()
        # Completeness без своего evaluator считает ошибкой каждую пустую ячейку колонки.
        if qc == 'completeness':
            return CompletenessValidator(rule_info)
        if rule_code == 'RCCONF_24.1':
            return ConformityValidator(rule_info)
        if rule_code == 'RCCONF_119.2' or ('payment terms' in rule_desc_lower and 'knb1' in rule_desc_lower and ('knvv' in rule_desc_lower)):
            return PaymentTermsConsistencyValidator(rule_info)
        if rule_code == 'RCCONF_113.1' or ('recon' in rule_desc_lower and 'account group' in rule_desc_lower):
            return ReconAccountConsistencyValidator(rule_info)
        if rule_code == 'RCCONF_63.1':
            return ConformityValidator(rule_info)
        if rule_code == 'RCCONF_15.1':
            return LogicalValidator(rule_info, self.error_manager)
        if rule_code in ['RCCOMP_375.1', 'RCCOMP_375.1.2']:
            return CompletenessValidator(rule_info)
        if rule_code in ['RCCONF_18.2', 'RCCONF_22.2', 'RCCONF_388.2']:
            return AdvancedSpecialCharactersValidator(rule_info)
        if rule_code == 'RCCONF_22.3':
            return UppercaseValidator(rule_info)
        if 'check if' in rule_desc_lower and 'equals' in rule_desc_lower:
            return CrossColumnEqualityCheckValidator(rule_info)
        elif 'cannot be the same' in rule_desc_lower or 'cannot be a the same' in rule_desc_lower:
            return CrossColumnEqualityValidator(rule_info)
        elif 'равен' in rule_desc_lower or 'равны' in rule_desc_lower:
            return CrossColumnEqualityValidator(rule_info)
        elif 'недопустимые пробелы' in rule_desc_lower or 'consecutive space' in rule_desc_lower or 'two or more consecutive' in rule_desc_lower:
            return ConsecutiveSpacesValidator(rule_info)
        elif 'специальные символы' in rule_desc_lower or 'special character' in rule_desc_lower:
            return SpecialCharactersValidator(rule_info)
        elif 'верхний регистр' in rule_desc_lower or 'uppercase' in rule_desc_lower or 'upper case' in rule_desc_lower or 'capital letters' in rule_desc_lower:
            return UppercaseValidator(rule_info)
        elif 'отсутствует' in rule_desc_lower or 'missing' in rule_desc_lower:
            return CompletenessValidator(rule_info)
        else:
            return ConformityValidator(rule_info)

    def _find_kunnr_column(self, df):
        if df is None or df.empty or (not hasattr(df, 'columns')):
            return None
        col_upper_map = {str(col).strip().upper(): col for col in df.columns}
        if 'KUNNR' in col_upper_map:
            return col_upper_map['KUNNR']
        for cu, col in col_upper_map.items():
            if 'KUNNR' in cu:
                return col
        for candidate in ('CUSTOMER', 'CUSTOMER_CODE', 'MC_CUSTOMER', 'KUNNR_KNA1', 'KUNN'):
            if candidate in col_upper_map:
                return col_upper_map[candidate]
        return None

    def _norm_customer_partner_key(self, v):
        if v is None or (isinstance(v, float) and pd.isna(v)):
            return ''
        s = str(v).replace('\ufeff', '').replace('\xa0', ' ').strip().strip("'").strip('"').strip()
        if s.lower() in {'', 'none', 'null', 'nan', '<na>', 'nat', '-', '.', 'n/a', 'na'}:
            return ''
        if re.fullmatch('\\d+\\.0+', s):
            s = s.split('.')[0]
        digits = re.sub('\\D', '', s)
        if not digits:
            return ''
        return digits.zfill(10)

    def _resolve_but0bk_partner_column(self, df, table_name='BUT0BK'):
        if df is None or df.empty:
            return None
        try:
            from utils.column_map_resolver import resolve_column_in_df
            for sap in ('PARTNER',):
                col = resolve_column_in_df(df, sap, table_name, self.column_map, parent_dir)
                if col:
                    return col
        except ImportError:
            pass
        for name in ('PARTNER', 'Business_Partner', 'BUSINESS_PARTNER'):
            for c in df.columns:
                if str(c).strip().upper() == name:
                    return c
        return self._find_partner_column(df, table_name=table_name)

    def _find_account_group_column(self, df):
        if df is None or df.empty:
            return None
        from utils.sap_account_keys import norm_sap_account_group
        priority = ('account_group_code', 'b.account_group_code', 'kna.ktokd', 'ktokd', 'b.ktokd', 'KTOKD', 'group_1', 'Group_1')
        col_by_lower = {str(c).strip().lower(): c for c in df.columns}
        best_col = None
        best_filled = -1
        for name in priority:
            col = col_by_lower.get(str(name).strip().lower())
            if not col:
                continue
            filled = int((df[col].apply(norm_sap_account_group) != '').sum())
            if filled > best_filled:
                best_filled = filled
                best_col = col
        return best_col

    def _rule_uses_dm_customer_general(self, rule) -> bool:
        """True if rule is tied to dm_customer_general datamart (hard KTOKD=9038 scope).

        Equipment rules (domain/sub_domain Equipment or dm_customer_equipment population)
        must NOT inherit the customer-general 9038 hard scope.
        """
        if not rule:
            return False
        domain = str(rule.get('domain') or '').strip().lower()
        sub_domain = str(rule.get('sub_domain') or '').strip().lower()
        if domain == 'equipment' or sub_domain == 'equipment':
            return False
        dm = rule.get('datamart_or_reference_table_used')
        if dm is None:
            return False
        if isinstance(dm, list):
            dm = ' '.join((str(x) for x in dm))
        dm_l = str(dm).lower()
        # Primary population is equipment mart → not customer-general 9038 scope
        if 'dm_customer_equipment' in dm_l:
            # Only treat as general if equipment is absent and general is present —
            # when both appear, equipment rules still must skip 9038 hard filter.
            return False
        return 'dm_customer_general' in dm_l

    def _rule_is_equipment(self, rule) -> bool:
        """Equipment domain / dm_customer_equipment — scope SWERK 36*/38*/39*."""
        if not rule:
            return False
        domain = str(rule.get('domain') or '').strip().lower()
        sub_domain = str(rule.get('sub_domain') or '').strip().lower()
        if domain == 'equipment' or sub_domain == 'equipment':
            return True
        dm = rule.get('datamart_or_reference_table_used')
        if dm is None:
            return False
        if isinstance(dm, list):
            dm = ' '.join((str(x) for x in dm))
        return 'dm_customer_equipment' in str(dm).lower()

    def _norm_swerk_value(self, v) -> str:
        if v is None or (isinstance(v, float) and pd.isna(v)):
            return ''
        s = str(v).strip().upper().replace(' ', '')
        if s.endswith('.0') and s[:-2].isdigit():
            s = s[:-2]
        if s.lower() in ('nan', 'none', 'null', 'na', '<na>', ''):
            return ''
        return s

    def _swerk_in_equipment_scope(self, v) -> bool:
        s = self._norm_swerk_value(v)
        if not s:
            return False
        return any(s.startswith(p) for p in self.EQUIPMENT_SWERK_PREFIXES)

    def _find_swerk_column(self, df):
        if df is None or df.empty:
            return None
        preferred = []
        for c in df.columns:
            cu = str(c).strip().upper().replace(' ', '').replace('_', '')
            if cu == 'SWERK':
                return c
            if cu in ('MAINTENANCEPLANT', 'MAINTPLANT', 'IWERK'):
                preferred.append(c)
        return preferred[0] if preferred else None

    def _norm_equipment_join_key(self, v) -> str:
        if v is None or (isinstance(v, float) and pd.isna(v)):
            return ''
        s = str(v).strip().upper()
        if s.endswith('.0') and s[:-2].replace('.', '', 1).isdigit():
            s = s.split('.')[0]
        if s.lower() in ('nan', 'none', 'null', 'na', '<na>', ''):
            return ''
        # JEST.OBJNR for equipment is often IE + EQUNR
        if s.startswith('IE') and len(s) > 2:
            s = s[2:]
        s = s.lstrip('0')
        return s or '0'

    def _get_vequi_swerk_lookup(self) -> dict:
        cached = getattr(self, '_vequi_swerk_lookup', None)
        if cached is not None:
            return cached
        vequi = None
        if hasattr(self, 'memory_manager'):
            vequi = self.memory_manager.get_table('V_EQUI')
        if (vequi is None or vequi.empty) and hasattr(self, 'memory_manager'):
            try:
                self.memory_manager.load_selected_tables_to_ram(['V_EQUI'], add_reference_tables=False)
                vequi = self.memory_manager.get_table('V_EQUI')
            except Exception:
                vequi = None
        lookup = {}
        if vequi is None or vequi.empty:
            self._vequi_swerk_lookup = lookup
            return lookup
        mapped = self._apply_rule_time_column_map(vequi.copy(), 'V_EQUI')
        swerk_col = self._find_swerk_column(mapped)
        equnr_col = None
        for name in ('EQUNR', 'EQUIPMENT', 'Equipment', 'EQUNR_V_EQUI'):
            hit = next((c for c in mapped.columns if str(c).strip().upper() == name.upper()), None)
            if hit and self._non_empty_key_count(mapped[hit]) > 0:
                equnr_col = hit
                break
        if not equnr_col:
            for c in mapped.columns:
                if 'EQUNR' in str(c).upper():
                    equnr_col = c
                    break
        if not swerk_col or not equnr_col:
            print(f'      [WARN] V_EQUI: нет EQUNR/SWERK для equipment plant scope (cols sample: {list(mapped.columns)[:12]})')
            self._vequi_swerk_lookup = lookup
            return lookup
        keys = mapped[equnr_col].apply(self._norm_equipment_join_key)
        swerks = mapped[swerk_col]
        for k, s in zip(keys.tolist(), swerks.tolist()):
            if not k or k in lookup:
                continue
            lookup[k] = s
        self._vequi_swerk_lookup = lookup
        print(f'      [CACHE] V_EQUI EQUNR->SWERK lookup: {len(lookup):,} keys (via [{equnr_col}]->[{swerk_col}])')
        return lookup

    def _get_vequi_matnr_swerk_lookup(self) -> dict:
        """MATNR -> SWERK from V_EQUI (for AUSP/INOB plant scope)."""
        cached = getattr(self, '_vequi_matnr_swerk_lookup', None)
        if cached is not None:
            return cached
        vequi = None
        if hasattr(self, 'memory_manager'):
            vequi = self.memory_manager.get_table('V_EQUI')
        if (vequi is None or vequi.empty) and hasattr(self, 'memory_manager'):
            try:
                self.memory_manager.ensure_table_loaded('V_EQUI', reload_if_empty=True)
                vequi = self.memory_manager.get_table('V_EQUI')
            except Exception:
                vequi = None
        lookup = {}
        if vequi is None or vequi.empty:
            self._vequi_matnr_swerk_lookup = lookup
            return lookup
        mapped = self._apply_rule_time_column_map(vequi.copy(), 'V_EQUI')
        swerk_col = self._find_swerk_column(mapped)
        matnr_col = self._find_col_by_names(mapped, ('MATNR', 'MZATNR', 'MATERIAL'))
        if not swerk_col or not matnr_col:
            print(f'      [WARN] V_EQUI: нет MATNR/SWERK для AUSP plant scope')
            self._vequi_matnr_swerk_lookup = lookup
            return lookup
        for mat, sw in zip(mapped[matnr_col].tolist(), mapped[swerk_col].tolist()):
            m = str(mat or '').strip()
            if not m:
                continue
            for k in (m, ltrim_zeros(m)):
                if k and k not in lookup:
                    lookup[k] = sw
        self._vequi_matnr_swerk_lookup = lookup
        print(f'      [CACHE] V_EQUI MATNR->SWERK: {len(lookup):,} keys (via [{matnr_col}]->[{swerk_col}])')
        return lookup

    def _attach_swerk_from_vequi_via_inob(self, df, table_name, rule_code):
        """AUSP.OBJEK (CUOBJ) -LTRIM-> INOB.CUOBJ -> MATNR -> V_EQUI.SWERK."""
        if df is None or df.empty:
            return df
        if self._find_swerk_column(df):
            return df
        objek_col = self._find_col_by_names(df, ('OBJEK', 'CUOBJ', 'EQUNR', 'OBJNR'))
        if not objek_col:
            print(f'      [WARN] {rule_code}: {table_name}: нет OBJEK для INOB→V_EQUI.SWERK')
            return df
        cu_to_mat = self._get_inob_cuobj_to_matnr()
        mat_to_sw = self._get_vequi_matnr_swerk_lookup()
        if not cu_to_mat:
            print(f'      [WARN] {rule_code}: INOB CUOBJ→MATNR пуст — SWERK для AUSP не подтянуть')
            return df
        if not mat_to_sw:
            print(f'      [WARN] {rule_code}: V_EQUI MATNR→SWERK пуст — plant scope не применён')
            return df
        out = df.copy()
        cu_keys = out[objek_col].apply(ltrim_zeros)
        mats = cu_keys.map(lambda c: cu_to_mat.get(c) or cu_to_mat.get(str(c or '').strip()) or '')
        def _sw(m):
            if not m:
                return ''
            return mat_to_sw.get(str(m).strip()) or mat_to_sw.get(ltrim_zeros(m)) or ''
        out['SWERK'] = mats.map(_sw)
        filled = self._non_empty_key_count(out['SWERK'])
        in_scope = int(out['SWERK'].apply(self._swerk_in_equipment_scope).sum())
        print(
            f'      [JOIN] {rule_code}: {table_name}.[{objek_col}] -LTRIM-> INOB -> MATNR -> V_EQUI.SWERK: '
            f'заполнено {filled:,}/{len(out):,}, в scope 36/38/39={in_scope:,}'
        )
        return out

    def _attach_swerk_from_vequi(self, df, table_name, rule_code):
        """Если SWERK нет на df — подтянуть из V_EQUI.
        AUSP_EQUIPMENT: OBJEK=CUOBJ → INOB → MATNR → SWERK.
        JEST/прочее: EQUNR/OBJNR → SWERK.
        """
        if df is None or df.empty:
            return df
        if self._find_swerk_column(df):
            return df
        tn = str(table_name or '').strip().upper()
        if tn == self.AUSP_EQUIPMENT_TABLE or (tn.startswith('AUSP_') and tn != 'AUSP'):
            return self._attach_swerk_from_vequi_via_inob(df, table_name, rule_code)
        key_col = None
        for name in ('EQUNR', 'OBJNR', 'OBJEK', 'Equipment', 'EQUIPMENT'):
            hit = next((c for c in df.columns if str(c).strip().upper() == name.upper()), None)
            if hit and self._non_empty_key_count(df[hit]) > 0:
                key_col = hit
                break
        if not key_col:
            for c in df.columns:
                cu = str(c).strip().upper()
                if cu in ('OBJEK', 'OBJNR', 'EQUNR') or 'EQUNR' in cu:
                    key_col = c
                    break
        if not key_col:
            print(f'      [WARN] {rule_code}: {tn}: нет EQUNR/OBJEK/OBJNR для JOIN V_EQUI.SWERK')
            return df
        lookup = self._get_vequi_swerk_lookup()
        if not lookup:
            print(f'      [WARN] {rule_code}: V_EQUI SWERK lookup пуст — plant scope не применён')
            return df
        out = df.copy()
        keys = out[key_col].apply(self._norm_equipment_join_key)
        out['SWERK'] = keys.map(lookup)
        filled = self._non_empty_key_count(out['SWERK'])
        print(
            f'      [JOIN] {rule_code}: {tn}.[{key_col}] -> V_EQUI.EQUNR -> SWERK: '
            f'заполнено {filled:,}/{len(out):,}'
        )
        return out

    def _scope_df_equipment_swerk(self, df, table_name, rule_code):
        """Оставить только SWERK LIKE 36% OR 38% OR 39%; остальное отбросить."""
        if df is None or df.empty:
            return df
        out = self._attach_swerk_from_vequi(df, table_name, rule_code)
        swerk_col = self._find_swerk_column(out)
        if not swerk_col:
            print(
                f'      [WARN] {rule_code}: колонка SWERK не найдена в {table_name} '
                f'и не подтянута из V_EQUI — equipment plant scope не применён'
            )
            return out
        before = len(out)
        mask = out[swerk_col].apply(self._swerk_in_equipment_scope)
        kept = out.loc[mask].copy()
        print(
            f'      [FILTER] {rule_code}: equipment SWERK LIKE 36%/38%/39% '
            f'-> {len(kept):,} из {before:,} (отброшено {before - len(kept):,})'
        )
        if kept.empty and before > 0:
            filled = self._non_empty_key_count(out[swerk_col])
            print(
                f'      [WARN] {rule_code}: после SWERK filter 0 строк '
                f'(SWERK заполнен у {filled:,}/{before:,}; нужен V_EQUI.SWERK 36*/38*/39* '
                f'через INOB для AUSP_EQUIPMENT)'
            )
        return kept

    def _find_col_by_names(self, df, names):
        if df is None or getattr(df, 'empty', True):
            return None
        upper_map = {str(c).strip().upper(): c for c in df.columns}
        for name in names:
            hit = upper_map.get(str(name).strip().upper())
            if hit is not None:
                return hit
        for name in names:
            nu = str(name).strip().upper().replace(' ', '').replace('_', '').replace('.', '')
            for c in df.columns:
                cu = str(c).strip().upper().replace(' ', '').replace('_', '').replace('.', '')
                if cu == nu or nu in cu:
                    return c
        return None

    def _append_result(self, result):
        """Строка в сводку. Повтор той же пары «правило + таблица» не добавляется."""
        code = str(result.get('rule_code') or '').strip().upper()
        table = str(result.get('table_name') or '').strip().upper()
        with self._results_lock:
            for existing in self.results:
                if str(existing.get('rule_code') or '').strip().upper() == code and str(existing.get('table_name') or '').strip().upper() == table:
                    print(f'      [WARN] {code}: повтор в отчёте пропущен ({table})')
                    return
            self.results.append(result)

    def _should_save_current_rule(self):
        tls = getattr(self._thread_rule_state, 'save_result', None)
        if tls is None:
            return bool(getattr(self, '_current_save_result', True))
        return bool(tls)

    def _warmup_equipment_lookups(self):
        if getattr(self, '_equipment_lookups_ready', False):
            return
        print('   [INFO] Equipment lookups: V_EQUI/INOB/AUSP_EQUIPMENT/JEST/TJ30T/MAKT (один раз, до правил)')
        self._get_vequi_dm_frame()
        self._get_inob_matnr_to_cuobj()
        self._get_inob_cuobj_to_matnr()
        self._get_ausp_equipment_char_by_cuobj('24', prefer_value_cols=('ATWRT', 'ATFLV', 'ATLFV'))
        self._get_ausp_equipment_char_by_cuobj('52', prefer_value_cols=('ATLFV', 'ATFLV', 'ATWRT'))
        self._get_vequi_equipment_attrs_lookup()
        self._get_vequi_by_matnr_lookup()
        self._get_jest_status_lookup()
        self._get_tj30t_estat_txt04_map()
        self._get_makt_english_by_matnr()
        self._equipment_lookups_ready = True

    def _load_table_for_equipment(self, table_name):
        tn = str(table_name or '').strip().upper()
        df = None
        if hasattr(self, 'memory_manager'):
            df = self.memory_manager.get_table(tn)
            if (df is None or df.empty) and hasattr(self.memory_manager, 'ensure_table_loaded'):
                try:
                    self.memory_manager.ensure_table_loaded(tn, reload_if_empty=True)
                    df = self.memory_manager.get_table(tn)
                except Exception:
                    pass
            if (df is None or df.empty) and hasattr(self.memory_manager, 'load_selected_tables_to_ram'):
                try:
                    self.memory_manager.load_selected_tables_to_ram([tn], add_reference_tables=False)
                    df = self.memory_manager.get_table(tn)
                except Exception:
                    df = None
        if df is None or df.empty:
            return pd.DataFrame()
        return self._apply_rule_time_column_map(df.copy(), tn)

    def _get_tj30t_estat_txt04_map(self) -> dict:
        """TJ30T (или alias TJ30J): SPRAS=E STSMA=CSEQ01 → ESTAT→TXT04."""
        cached = getattr(self, '_tj30t_estat_txt04_map', None)
        if cached is not None:
            return cached
        with self._equipment_lookup_lock:
            cached = getattr(self, '_tj30t_estat_txt04_map', None)
            if cached is not None:
                return cached
            return self._build_tj30t_estat_txt04_map()

    def _build_tj30t_estat_txt04_map(self) -> dict:
        physical = None
        try:
            if hasattr(self.memory_manager, '_find_tj30t_physical'):
                physical = self.memory_manager._find_tj30t_physical()
        except Exception:
            physical = None
        tj = self._load_table_for_equipment('TJ30T')
        if (tj is None or tj.empty) and physical:
            tj = self._load_table_for_equipment(physical)
        if tj is None or tj.empty:
            self._tj30t_estat_txt04_map = {}
            hint = f' (в БД есть {physical})' if physical else ''
            near = ''
            try:
                all_names = self.memory_manager._get_all_table_names()
                near_list = [n for n in all_names if str(n).upper().startswith('TJ30')]
                if near_list:
                    near = f'; похожие таблицы: {near_list}'
            except Exception:
                pass
            print(
                f'      [WARN] TJ30T пуста/не найдена{hint}{near} — '
                f'нужна TJ30T (ESTAT, TXT04, STSMA=CSEQ01, SPRAS=E), не путать с TJ30J если структура другая'
            )
            return self._tj30t_estat_txt04_map

        src = physical or 'TJ30T'
        if physical and str(physical).upper() != 'TJ30T':
            print(f'      [INFO] TJ30T: используем alias {physical} ({len(tj):,} строк)')

        spras_col = self._find_col_by_names(tj, ('SPRAS', 'LANGU', 'LANGUAGE'))
        stsma_col = self._find_col_by_names(tj, ('STSMA', 'STATUS_PROFILE'))
        estat_col = self._find_col_by_names(tj, ('ESTAT', 'STAT', 'STATUS'))
        txt_col = self._find_col_by_names(tj, ('TXT04', 'TXT30', 'equipment_status_code', 'STATUS_TEXT'))
        print(
            f'      [DEBUG] {src} cols: SPRAS={spras_col}, STSMA={stsma_col}, '
            f'ESTAT={estat_col}, TXT={txt_col}; rows={len(tj):,}'
        )
        if not estat_col or not txt_col:
            self._tj30t_estat_txt04_map = {}
            print(f'      [WARN] {src}: нет ESTAT/TXT04 — map=0. Нужны колонки ESTAT + TXT04.')
            return self._tj30t_estat_txt04_map

        filtered = filter_tj30t_dm(tj, spras_col=spras_col, stsma_col=stsma_col)
        stage = 'SPRAS=E + STSMA=CSEQ01'
        if filtered is None or filtered.empty:
            # fallback: only STSMA
            if stsma_col:
                filtered = tj.loc[tj[stsma_col].astype(str).str.strip().str.upper() == 'CSEQ01'].copy()
                stage = 'STSMA=CSEQ01 (без SPRAS)'
            if filtered is None or filtered.empty:
                filtered = tj.copy()
                stage = 'без фильтра (весь dump)'
                print(f'      [WARN] {src}: после CSEQ01/SPRAS пусто — пробуем все строки')

        mapping = build_estat_to_txt04(filtered, estat_col=estat_col, txt_col=txt_col)
        self._tj30t_estat_txt04_map = mapping
        cooler_hits = sum(1 for v in mapping.values() if str(v).upper() in COOLER_STATUS_CODES)
        print(
            f'      [CACHE] TJ30T via {src} ({stage}) ESTAT→TXT04: {len(mapping):,} '
            f'(cooler codes in map={cooler_hits})'
        )
        return mapping

    def _map_jest_stat_to_status_code(self, series) -> pd.Series:
        """JEST.STAT → TJ30T.TXT04; fallback raw if already PLCD-like."""
        mp = self._get_tj30t_estat_txt04_map()

        def _one(v):
            k = norm_objnr(v)
            if k and k in mp:
                return mp[k]
            return norm_equipment_status(v)

        return series.apply(_one)

    def _get_vequi_dm_frame(self) -> pd.DataFrame:
        """Filtered V_EQUI per dm_customer_equipment (DATBI/KUNDE/SPRAS)."""
        cached = getattr(self, '_vequi_dm_frame', None)
        if cached is not None:
            return cached
        with self._equipment_lookup_lock:
            cached = getattr(self, '_vequi_dm_frame', None)
            if cached is not None:
                return cached
            return self._build_vequi_dm_frame()

    def _build_vequi_dm_frame(self) -> pd.DataFrame:
        vequi = self._load_table_for_equipment('V_EQUI')
        if vequi is None or vequi.empty:
            self._vequi_dm_frame = pd.DataFrame()
            return self._vequi_dm_frame
        equnr_col = self._find_col_by_names(vequi, ('EQUNR', 'Equipment', 'EQUIPMENT'))
        datbi_col = self._find_col_by_names(vequi, ('DATBI', 'VALID_TO', 'valid_to'))
        spras_col = self._find_col_by_names(vequi, ('SPRAS', 'LANGU', 'LANGUAGE'))
        kunde_col = self._find_col_by_names(vequi, ('KUNDE', 'KUNNR', 'Customer', 'CUSTOMER'))
        filtered = filter_vequi_dm(
            vequi,
            equnr_col=equnr_col,
            datbi_col=datbi_col,
            spras_col=spras_col,
            kunde_col=kunde_col,
        )
        self._vequi_dm_frame = filtered
        print(
            f'      [FILTER] V_EQUI dm_customer_equipment: {len(filtered):,}/{len(vequi):,} '
            f'(DATBI open, KUNDE NOT NULL, prefer SPRAS=E)'
        )
        return filtered

    def _ausp_equipment_empty_skip_reason(self) -> str:
        """Подробная причина пустой AUSP_EQUIPMENT (обычная таблица, без AUSP-fallback)."""
        physical = None
        in_sqlite = False
        sqlite_n = None
        try:
            if hasattr(self.memory_manager, '_find_ausp_equipment_physical'):
                physical = self.memory_manager._find_ausp_equipment_physical()
            in_sqlite = bool(self.memory_manager.db_has_table(self.AUSP_EQUIPMENT_TABLE))
            if not in_sqlite and physical:
                in_sqlite = True
        except Exception:
            in_sqlite = False
        try:
            sqlite_n = self.memory_manager._sqlite_table_row_count(self.AUSP_EQUIPMENT_TABLE)
        except Exception:
            sqlite_n = None
        ram_n = 0
        try:
            df = self.memory_manager.get_table(self.AUSP_EQUIPMENT_TABLE)
            ram_n = 0 if df is None else len(df)
        except Exception:
            ram_n = 0
        if not in_sqlite or sqlite_n is None:
            return (
                'AUSP_EQUIPMENT нет в SQLite (таблица не создана). '
                'Ищем также AUSP_EQUIPMEN / AUSP_EQUIP / AUSP_EQ. '
                'Загрузите пункт меню 6 (или 1 → AUSP_EQUIPMENT): '
                'db/AUSP_EQUIPMENT.xlsx (или AUSP_EQUIPMEN.xlsx) / папка, либо AUSP.xlsx с ATINN 24/27/30/52.'
            )
        phys_note = f' (физическое имя в БД: {physical})' if physical and str(physical).upper() != self.AUSP_EQUIPMENT_TABLE else ''
        return (
            f'AUSP_EQUIPMENT в SQLite пуста{phys_note} (COUNT(*)={sqlite_n}, RAM={ram_n}). '
            f'Перезалейте дамп (меню 6): db/AUSP_EQUIPMENT.xlsx. Customer AUSP сюда не подмешивается.'
        )

    def _summarize_cooler_scope_skips(self, reasons: list[str], *, n_input: int, rule_code: str, extras: str = '') -> str:
        from collections import Counter
        cnt = Counter([r for r in reasons if r])
        parts = [f'{k}={v}' for k, v in cnt.most_common()]
        breakdown = '; '.join(parts) if parts else 'нет детализации'
        extra = f' {extras}' if extras else ''
        return (
            f'{rule_code}: нет строк в cooler scope после фильтров '
            f'(вход={n_input:,}, все пропущены). Причины: {breakdown}.{extra} '
            f'Нужны: V_EQUI (DATBI open, KUNDE NOT NULL, TYPBZ) + AUSP ATINN=24 ATWRT=COOLER (via INOB), '
            f'JEST INACT!=X + TJ30T STSMA=CSEQ01→TXT04 in {sorted(COOLER_STATUS_CODES)}, '
            f'KNA1.KTOKD not LIKE 7%.'
        )

    def _get_inob_matnr_to_cuobj(self) -> dict:
        """MATNR (INOB.OBJEK) -> LTRIM(CUOBJ) for AUSP characteristic joins."""
        cached = getattr(self, '_inob_matnr_to_cuobj', None)
        if cached is not None:
            return cached
        with self._equipment_lookup_lock:
            cached = getattr(self, '_inob_matnr_to_cuobj', None)
            if cached is not None:
                return cached
            return self._build_inob_matnr_to_cuobj()

    def _build_inob_matnr_to_cuobj(self) -> dict:
        inob = self._load_table_for_equipment('INOB')
        out = {}
        if inob is None or inob.empty:
            self._inob_matnr_to_cuobj = out
            print('      [WARN] INOB пуста — нет MATNR→CUOBJ для AUSP ATINN=24 (cde_type)')
            return out
        cuobj_col = self._find_col_by_names(inob, ('CUOBJ', 'CUOBJ_IN', 'INSTANCE'))
        objek_col = self._find_col_by_names(inob, ('OBJEK', 'MATNR', 'OBJECT'))
        if not cuobj_col or not objek_col:
            self._inob_matnr_to_cuobj = out
            return out
        for mat, cu in zip(inob[objek_col].tolist(), inob[cuobj_col].tolist()):
            m = str(mat or '').strip()
            c = ltrim_zeros(cu)
            if not m or not c:
                continue
            for k in (m, ltrim_zeros(m)):
                if k and k not in out:
                    out[k] = c
        self._inob_matnr_to_cuobj = out
        print(f'      [CACHE] INOB MATNR→CUOBJ: {len(out):,}')
        return out

    def _get_ausp_equipment_char_by_cuobj(self, atinn: str, *, prefer_value_cols=None) -> dict:
        """LTRIM(AUSP.OBJEK)=CUOBJ → characteristic value for given ATINN (AUSP_EQUIPMENT)."""
        atinn_n = str(atinn or '').strip()
        prefer = prefer_value_cols or ('ATWRT', 'ATFLV', 'ATLFV')
        cache_attr = f'_ausp_eq_char_{atinn_n}_{"_".join(prefer)}'
        cached = getattr(self, cache_attr, None)
        if cached is not None:
            return cached
        with self._equipment_lookup_lock:
            cached = getattr(self, cache_attr, None)
            if cached is not None:
                return cached
            built = self._build_ausp_equipment_char_by_cuobj(atinn_n, prefer, cache_attr)
            return built

    def _build_ausp_equipment_char_by_cuobj(self, atinn_n, prefer, cache_attr) -> dict:
        out = {}
        df = self._load_table_for_equipment(self.AUSP_EQUIPMENT_TABLE)
        if df is None or df.empty:
            setattr(self, cache_attr, out)
            print(f'      [WARN] AUSP_EQUIPMENT пуста — нет ATINN={atinn_n}')
            return out
        atinn_col, atwrt_col = self._find_ausp_columns(df.columns, self.AUSP_EQUIPMENT_TABLE)
        objek_col = self._find_col_by_names(df, ('OBJEK', 'CUOBJ', 'EQUNR', 'OBJNR'))
        val_col = None
        for name in prefer:
            hit = self._find_col_by_names(df, (name,))
            if hit:
                val_col = hit
                break
        if not val_col:
            val_col = atwrt_col
        if not atinn_col or not val_col or not objek_col:
            setattr(self, cache_attr, out)
            print(f'      [WARN] AUSP_EQUIPMENT: нет колонок ATINN/OBJEK/value для ATINN={atinn_n}')
            return out
        work = df[[objek_col, atinn_col, val_col]].copy()
        work['_atinn'] = work[atinn_col].apply(self._normalize_atinn_for_filter)
        work = work[work['_atinn'] == atinn_n]
        for objek, val in zip(work[objek_col].tolist(), work[val_col].tolist()):
            k = ltrim_zeros(objek)
            if not k or k in out:
                continue
            s = '' if val is None else str(val).strip()
            if s and s.lower() not in ('none', 'null', 'nan', '<na>'):
                out[k] = s
        setattr(self, cache_attr, out)
        label = 'cde_type' if atinn_n == '24' else f'ATINN={atinn_n}'
        print(f'      [CACHE] AUSP_EQUIPMENT {label} → {val_col}: {len(out):,} CUOBJ')
        return out

    def _get_vequi_equipment_attrs_lookup(self) -> dict:
        """OBJNR/EQUNR -> {model, cde_type(ATINN24), kunde, matnr, ...} after DM filters."""
        cached = getattr(self, '_vequi_equipment_attrs_lookup', None)
        if cached is not None:
            return cached
        with self._equipment_lookup_lock:
            cached = getattr(self, '_vequi_equipment_attrs_lookup', None)
            if cached is not None:
                return cached
            return self._build_vequi_equipment_attrs_lookup()

    def _build_vequi_equipment_attrs_lookup(self) -> dict:
        vequi = self._get_vequi_dm_frame()
        lookup = {}
        if vequi is None or vequi.empty:
            self._vequi_equipment_attrs_lookup = lookup
            return lookup
        equnr_col = self._find_col_by_names(vequi, ('EQUNR', 'Equipment', 'EQUIPMENT'))
        objnr_col = self._find_col_by_names(vequi, ('OBJNR',))
        model_col = self._find_col_by_names(vequi, ('TYPBZ', 'equipment_model', 'equimpment_model', 'MODEL'))
        eqtyp_col = self._find_col_by_names(vequi, ('EQTYP', 'equipment_category_code'))
        kunde_col = self._find_col_by_names(vequi, ('KUNDE', 'KUNNR', 'Customer', 'CUSTOMER'))
        matnr_col = self._find_col_by_names(vequi, ('MATNR', 'MZATNR', 'MATERIAL', 'material_code'))
        if not equnr_col and not objnr_col:
            print(f'      [WARN] V_EQUI: нет EQUNR/OBJNR (cols: {list(vequi.columns)[:12]})')
            self._vequi_equipment_attrs_lookup = lookup
            return lookup

        mat_to_cu = self._get_inob_matnr_to_cuobj()
        cde_by_cu = self._get_ausp_equipment_char_by_cuobj('24', prefer_value_cols=('ATWRT', 'ATFLV', 'ATLFV'))

        def _cde_for_matnr(mat):
            if not mat:
                return ''
            cu = mat_to_cu.get(str(mat).strip()) or mat_to_cu.get(ltrim_zeros(mat))
            if not cu:
                return ''
            return cde_by_cu.get(ltrim_zeros(cu)) or cde_by_cu.get(str(cu).strip()) or ''

        def _put(key, row_attrs):
            if key and key not in lookup:
                lookup[key] = row_attrs

        cde_hit = 0
        for idx in vequi.index:
            equnr = self._norm_equipment_join_key(vequi.at[idx, equnr_col]) if equnr_col else ''
            objnr = norm_objnr(vequi.at[idx, objnr_col]) if objnr_col else ''
            matnr = vequi.at[idx, matnr_col] if matnr_col else ''
            cde = _cde_for_matnr(matnr)
            if cde:
                cde_hit += 1
            attrs = {
                'equipment_model': vequi.at[idx, model_col] if model_col else '',
                'cde_type': cde,
                'equipment_category_code': vequi.at[idx, eqtyp_col] if eqtyp_col else '',
                'kunde': vequi.at[idx, kunde_col] if kunde_col else '',
                'matnr': matnr,
                'objnr': objnr,
                'equnr': equnr,
            }
            _put(objnr, attrs)
            _put(equnr, attrs)
            if objnr.startswith('IE') and len(objnr) > 2:
                _put(self._norm_equipment_join_key(objnr), attrs)
        self._vequi_equipment_attrs_lookup = lookup
        print(
            f'      [CACHE] V_EQUI equipment attrs: {len(lookup):,} keys '
            f'(model={model_col}, cde_type=AUSP ATINN=24 via INOB hit≈{cde_hit:,}, '
            f'kunde={kunde_col}, matnr={matnr_col})'
        )
        return lookup

    def _get_vequi_by_matnr_lookup(self) -> dict:
        """MATNR -> attrs (for INOB.OBJEK = EQ.MATNR)."""
        cached = getattr(self, '_vequi_by_matnr_lookup', None)
        if cached is not None:
            return cached
        with self._equipment_lookup_lock:
            cached = getattr(self, '_vequi_by_matnr_lookup', None)
            if cached is not None:
                return cached
            return self._build_vequi_by_matnr_lookup()

    def _build_vequi_by_matnr_lookup(self) -> dict:
        by_key = self._get_vequi_equipment_attrs_lookup()
        out = {}
        for attrs in by_key.values():
            mat = str(attrs.get('matnr') or '').strip()
            if not mat or mat in out:
                continue
            out[mat] = attrs
            out[ltrim_zeros(mat)] = attrs
        self._vequi_by_matnr_lookup = out
        print(f'      [CACHE] V_EQUI by MATNR: {len(out):,} keys')
        return out

    def _get_inob_cuobj_to_matnr(self) -> dict:
        cached = getattr(self, '_inob_cuobj_to_matnr', None)
        if cached is not None:
            return cached
        with self._equipment_lookup_lock:
            cached = getattr(self, '_inob_cuobj_to_matnr', None)
            if cached is not None:
                return cached
            return self._build_inob_cuobj_to_matnr()

    def _build_inob_cuobj_to_matnr(self) -> dict:
        inob = self._load_table_for_equipment('INOB')
        if inob is None or inob.empty:
            self._inob_cuobj_to_matnr = {}
            print('      [WARN] INOB пуста — AUSP characteristics не сджойнятся на V_EQUI.MATNR')
            return self._inob_cuobj_to_matnr
        cuobj_col = self._find_col_by_names(inob, ('CUOBJ', 'CUOBJ_IN', 'INSTANCE'))
        objek_col = self._find_col_by_names(inob, ('OBJEK', 'MATNR', 'OBJECT'))
        mapping = build_cuobj_to_matnr(inob, cuobj_col=cuobj_col, objek_col=objek_col)
        self._inob_cuobj_to_matnr = mapping
        print(f'      [CACHE] INOB CUOBJ→MATNR: {len(mapping):,} (LTRIM zeros)')
        return mapping

    def _get_jest_status_lookup(self) -> dict:
        """OBJNR/EQUNR -> TXT04 status (JEST INACT!=X + TJ30T CSEQ01)."""
        cached = getattr(self, '_jest_cooler_status_lookup', None)
        if cached is not None:
            return cached
        with self._equipment_lookup_lock:
            cached = getattr(self, '_jest_cooler_status_lookup', None)
            if cached is not None:
                return cached
            return self._build_jest_status_lookup()

    def _build_jest_status_lookup(self) -> dict:
        jest = self._load_table_for_equipment('JEST')
        lookup = {}
        if jest is None or jest.empty:
            self._jest_cooler_status_lookup = lookup
            return lookup
        obj_col = self._find_col_by_names(jest, ('OBJNR', 'EQUNR', 'OBJEK', 'Equipment'))
        stat_col = self._find_col_by_names(jest, ('STAT', 'STATUS', 'ESTAT'))
        inact_col = self._find_col_by_names(jest, ('INACT', 'INACTIVE'))
        if not obj_col or not stat_col:
            self._jest_cooler_status_lookup = lookup
            return lookup
        jest_f = filter_jest_dm(jest, inact_col=inact_col)
        status_s = self._map_jest_stat_to_status_code(jest_f[stat_col])
        for obj, st in zip(jest_f[obj_col].tolist(), status_s.tolist()):
            st_n = norm_equipment_status(st)
            if st_n not in COOLER_STATUS_CODES:
                continue
            k_full = norm_objnr(obj)
            k_eq = self._norm_equipment_join_key(obj)
            for k in (k_full, k_eq):
                if k and k not in lookup:
                    lookup[k] = st_n
        self._jest_cooler_status_lookup = lookup
        print(f'      [CACHE] JEST+TJ30T cooler status: {len(lookup):,} keys (INACT!=X)')
        return lookup

    def _attach_equipment_vequi_kna1_attrs(self, df, table_name, rule_code, key_candidates=None, via_inob=False):
        """
        Attach model/cde_type/KUNDE/AUFSD/KTOKD.
        Default: join V_EQUI by OBJNR/EQUNR (JEST path).
        via_inob=True: AUSP.OBJEK --LTRIM--> INOB.CUOBJ --> MATNR --> V_EQUI.
        """
        if df is None or df.empty:
            return df
        out = df.copy()
        attrs_by_eq = self._get_vequi_equipment_attrs_lookup()

        if via_inob:
            key_col = None
            for name in (key_candidates or ('_eq_key', 'OBJEK', 'CUOBJ')):
                hit = self._find_col_by_names(out, (name,))
                if hit and self._non_empty_key_count(out[hit]) > 0:
                    key_col = hit
                    break
            if not key_col:
                print(f'      [WARN] {rule_code}: нет OBJEK для INOB join')
                return out
            cuobj_to_mat = self._get_inob_cuobj_to_matnr()
            mat_to_attrs = self._get_vequi_by_matnr_lookup()
            cu_keys = out[key_col].apply(ltrim_zeros)
            out['_cuobj'] = cu_keys
            out['_matnr'] = cu_keys.map(cuobj_to_mat)
            def _attrs_from_mat(m):
                if not m:
                    return {}
                return mat_to_attrs.get(str(m).strip()) or mat_to_attrs.get(ltrim_zeros(m)) or {}
            mapped = out['_matnr'].apply(_attrs_from_mat)
            out['equipment_model'] = mapped.map(lambda a: a.get('equipment_model'))
            out['cde_type'] = mapped.map(lambda a: a.get('cde_type'))
            out['KUNDE'] = mapped.map(lambda a: a.get('kunde'))
            out['KUNNR'] = out['KUNDE']
            out['_eq_objnr'] = mapped.map(lambda a: a.get('objnr') or a.get('equnr') or '')
            filled = int(sum(1 for v in out['_matnr'].tolist() if str(v or '').strip() not in ('', 'nan', 'None')))
            print(
                f'      [JOIN] {rule_code}: AUSP.[{key_col}] -LTRIM-> INOB.CUOBJ -> MATNR -> V_EQUI: '
                f'{filled:,}/{len(out):,}'
            )
        else:
            key_col = None
            names = key_candidates or ('OBJNR', 'EQUNR', 'OBJEK', 'Equipment', 'EQUIPMENT')
            for name in names:
                hit = self._find_col_by_names(out, (name,))
                if hit and self._non_empty_key_count(out[hit]) > 0:
                    key_col = hit
                    break
            if not key_col:
                print(f'      [WARN] {rule_code}: нет OBJNR/EQUNR для V_EQUI attrs')
                return out
            keys_full = out[key_col].apply(norm_objnr)
            keys_eq = out[key_col].apply(self._norm_equipment_join_key)

            def _attrs(i):
                return attrs_by_eq.get(keys_full.loc[i]) or attrs_by_eq.get(keys_eq.loc[i]) or {}

            mapped = pd.Series({i: _attrs(i) for i in out.index})
            out['_eq_key'] = keys_eq
            out['equipment_model'] = mapped.map(lambda a: a.get('equipment_model'))
            out['cde_type'] = mapped.map(lambda a: a.get('cde_type'))
            out['KUNDE'] = mapped.map(lambda a: a.get('kunde'))
            out['KUNNR'] = out['KUNDE']
            filled_m = int(sum(
                1 for v in out['equipment_model'].tolist()
                if str(v or '').strip() not in ('', 'nan', 'None', 'NaN', '<NA>')
            ))
            print(
                f'      [JOIN] {rule_code}: {table_name}.[{key_col}] -> V_EQUI.OBJNR '
                f'(dm filter): model filled ~{filled_m:,}/{len(out):,}'
            )

        out = self._add_order_block_code_from_kna1_customer(out, table_name, rule_code, join_col='KUNNR')
        if not self._find_account_group_column(out):
            out = self._add_account_group_code_from_kna1(out, table_name, rule_code)
        return out

    def _equipment_field_is_empty(self, v) -> bool:
        """True if field is missing for Completeness (incl. SAP zero-dates 00000000)."""
        if v is None:
            return True
        try:
            if pd.isna(v):
                return True
        except Exception:
            pass
        s = str(v).replace('\ufeff', '').replace('\xa0', ' ').strip()
        if not s or s.lower() in ('none', 'null', 'nan', '<na>', 'nat', 'n/a', 'na', 'none'):
            return True
        if s in ('-', '.', '/', '\\', '--', '...', '....', '""', "''"):
            return True
        # SAP date / numeric empty
        digits = re.sub(r'\D', '', s)
        if digits and set(digits) <= {'0'}:
            return True
        if re.fullmatch(r'-?0+(?:[.,]0+)?', s.replace(' ', '')):
            return True
        return False

    def _equipment_date_is_null_like(self, v) -> bool:
        """
        Empty for date Conformity rules (format/past): NULL-like → skip '', not error.
        Non-date garbage with letters (e.g. 'ABC') is NOT empty — format rule must fail it.
        """
        if self._equipment_field_is_empty(v):
            return True
        s = str(v).replace('\ufeff', '').replace('\xa0', ' ').strip()
        if not s:
            return True
        digits = re.sub(r'\D', '', s)
        if digits and set(digits) <= {'0'}:
            return True
        if not digits and not re.search(r'[A-Za-zА-Яа-я]', s):
            return True
        return False

    def _scope_vequi_cooler_population(self, df, rule_code):
        """
        Population for equipment Completeness:
        V_EQUI dm filter + cde_type=AUSP ATINN=24 ATWRT == COOLER + status in cooler set.
        """
        if df is None or df.empty:
            return (df, f'{rule_code}: V_EQUI пуста')
        work = df.copy()
        objnr_col = self._find_col_by_names(work, ('OBJNR',))
        equnr_col = self._find_col_by_names(work, ('EQUNR', 'Equipment'))

        dm = self._get_vequi_dm_frame()
        if dm is not None and not dm.empty and equnr_col:
            dm_eq = self._find_col_by_names(dm, ('EQUNR', 'Equipment'))
            if dm_eq:
                allowed = set(dm[dm_eq].apply(self._norm_equipment_join_key).tolist())
                keys = work[equnr_col].apply(self._norm_equipment_join_key)
                before = len(work)
                work = work.loc[keys.isin(allowed)].copy()
                print(f'      [FILTER] {rule_code}: V_EQUI dm (DATBI/KUNDE/SPRAS) -> {len(work):,}/{before:,}')
                if work.empty:
                    return (work, f'{rule_code}: нет строк V_EQUI после dm_customer_equipment (DATBI open, KUNDE NOT NULL)')

        # cde_type = at24.ATWRT (NOT EQART)
        attrs = self._get_vequi_equipment_attrs_lookup()
        key_col = objnr_col or equnr_col
        if not key_col:
            return (work, f'{rule_code}: нет ключа EQUNR/OBJNR для cde_type (AUSP ATINN=24)')
        keys_full = work[key_col].apply(norm_objnr) if objnr_col and key_col == objnr_col else work[key_col].apply(self._norm_equipment_join_key)
        keys_eq = work[key_col].apply(self._norm_equipment_join_key)
        work['cde_type'] = [
            (attrs.get(keys_full.loc[i]) or attrs.get(keys_eq.loc[i]) or {}).get('cde_type')
            for i in work.index
        ]

        status_lookup = self._get_jest_status_lookup()
        if objnr_col:
            work['equipment_status_code'] = work[objnr_col].map(
                lambda v: status_lookup.get(norm_objnr(v)) or status_lookup.get(self._norm_equipment_join_key(v), '')
            )
        elif equnr_col:
            work['equipment_status_code'] = work[equnr_col].map(
                lambda v: status_lookup.get(self._norm_equipment_join_key(v), '')
            )
        else:
            return (work, f'{rule_code}: нет OBJNR/EQUNR для статуса JEST+TJ30T')

        before = len(work)
        cde_ok = work['cde_type'].map(norm_cde_type) == 'COOLER'
        st_ok = work['equipment_status_code'].map(norm_equipment_status).isin(COOLER_STATUS_CODES)
        scoped = work.loc[cde_ok & st_ok].copy()
        print(
            f'      [FILTER] {rule_code}: cooler scope cde_type(ATINN24)=COOLER + status in '
            f'{sorted(COOLER_STATUS_CODES)} -> {len(scoped):,}/{before:,} '
            f'(cde_ok={int(cde_ok.sum()):,}, status_ok={int(st_ok.sum()):,})'
        )
        if scoped.empty:
            at24_n = len(self._get_ausp_equipment_char_by_cuobj('24') or {})
            return (
                scoped,
                f'{rule_code}: нет cooler population (cde_type=AUSP ATINN=24 ATWRT=COOLER и status in '
                f'{sorted(COOLER_STATUS_CODES)}; вход={before:,}, cde_ok={int(cde_ok.sum()):,}, '
                f'status_ok={int(st_ok.sum()):,}, ATINN24 map={at24_n:,}, '
                f'TJ30T map={len(self._get_tj30t_estat_txt04_map() or {}):,})',
            )
        return (scoped, None)

    def _process_equipment_ausp_char_completeness(self, rule_code, df, table_name, rule, save_result, timestamp):
        """
        RCCOMP_278.1/278.2/340.1/341.1 — Completeness char values on AUSP_EQUIPMENT.
        ATINN 52: value from ATLFV (DM number_of_doors), not ATWRT.
        Cooler-scoped rules: only evaluate after model + cde_type=COOLER + status + !KTOKD 7%.
        """
        meta = self.EQUIPMENT_AUSP_CHAR_COMPLETENESS_RULES[rule_code]
        atinn = meta['atinn']
        logical = meta['logical']
        pivot_name = meta['pivot_col']
        require_scope = bool(meta.get('require_cooler_scope'))

        pivoted = self._pivot_ausp_equipment_by_objek(df)
        if pivoted is None or pivoted.empty:
            self._log_skipped_rule(rule, table_name, f'{rule_code}: не удалось pivot AUSP_EQUIPMENT', timestamp)
            return (0, 0)

        val_col = self._find_col_by_names(pivoted, (pivot_name, logical, f'ATINN_{atinn}'))
        if not val_col:
            # long format fallback: filter ATINN and pick ATLFV/ATWRT
            atinn_col, atwrt_col = self._find_ausp_columns(df.columns, table_name)
            atlfv_col = self._find_col_by_names(df, meta.get('value_cols') or ('ATWRT',))
            objek_col = self._find_col_by_names(df, ('OBJEK', 'CUOBJ'))
            if not atinn_col or not objek_col:
                self._log_skipped_rule(rule, table_name, f'{rule_code}: нет ATINN_{atinn} после pivot и нет long ATINN/OBJEK', timestamp)
                return (0, 0)
            work = df.loc[df[atinn_col].apply(self._normalize_atinn_for_filter) == str(atinn)].copy()
            if work.empty:
                self._log_skipped_rule(rule, table_name, f'{rule_code}: нет строк ATINN={atinn}', timestamp)
                return (0, 0)
            use_col = atlfv_col or atwrt_col
            work['_eq_key'] = work[objek_col].apply(ltrim_zeros)
            work[pivot_name] = work[use_col]
            pivoted = work.drop_duplicates(subset=['_eq_key'], keep='last')
            val_col = pivot_name

        work = pivoted.copy()
        if require_scope:
            work = self._attach_equipment_vequi_kna1_attrs(
                work, table_name, rule_code, key_candidates=('_eq_key', 'OBJEK'), via_inob=True
            )
            cde24 = self._find_col_by_names(work, ('ATINN_24',))
            if cde24:
                work['cde_type'] = work[cde24]
            elif 'cde_type' not in work.columns:
                work['cde_type'] = ''
            status_lookup = self._get_jest_status_lookup()
            objnr_s = work['_eq_objnr'] if '_eq_objnr' in work.columns else work.get('_eq_key')
            if objnr_s is not None:
                work['equipment_status_code'] = objnr_s.map(
                    lambda k: status_lookup.get(norm_objnr(k)) or status_lookup.get(self._norm_equipment_join_key(k), '')
                )
            else:
                work['equipment_status_code'] = ''
            ag_col = self._find_account_group_column(work)
            if not ag_col:
                self._log_skipped_rule(rule, table_name, f'{rule_code}: нет account_group (KNA1 via V_EQUI.KUNDE)', timestamp)
                return (0, 0)
            if 'equipment_model' not in work.columns:
                self._log_skipped_rule(rule, table_name, f'{rule_code}: нет equipment_model после INOB→V_EQUI', timestamp)
                return (0, 0)

            keep_idx = []
            skip_reasons = []
            for idx in work.index:
                why = cooler_scope_skip_reason(
                    model=work.at[idx, 'equipment_model'],
                    cde_type=work.at[idx, 'cde_type'],
                    status=work.at[idx, 'equipment_status_code'],
                    account_group=work.at[idx, ag_col],
                    require_model=True,
                    require_doors=False,
                    require_category=False,
                )
                if why:
                    skip_reasons.append(why)
                    continue
                keep_idx.append(idx)
            if not keep_idx:
                msg = self._summarize_cooler_scope_skips(skip_reasons, n_input=len(work), rule_code=rule_code)
                self._log_skipped_rule(rule, table_name, msg, timestamp)
                return (0, 0)
            work = work.loc[keep_idx].copy()
            print(f'      [FILTER] {rule_code}: cooler scope → {len(work):,} строк (char ATINN={atinn})')

        empty_mask = work[val_col].apply(self._equipment_field_is_empty)
        total_rows = len(work)
        error_count = int(empty_mask.sum())
        print(
            f'      [COMPLETENESS] {rule_code}: {logical} [{val_col}] ATINN={atinn} — '
            f'пусто={error_count:,} / оценено={total_rows:,}'
            + (' (cooler scope)' if require_scope else '')
        )

        validator = CompletenessValidator({
            'rule_code': rule_code,
            'rule_description': rule.get('rule_description', ''),
            'quality_category': 'Completeness',
            'table_name': table_name,
            'matched_column': val_col,
            'original_column': rule.get('column_name_checked', pivot_name),
        })
        err_desc = f'Missing {logical} (ATINN={atinn}, col={val_col})'
        error_df = validator._prepare_error_dataframe(work, empty_mask, 'COMPLETENESS', err_desc) if error_count > 0 else None
        if error_df is not None and not error_df.empty:
            if 'cde_type' in work.columns:
                error_df['LOOKUP_CDE_TYPE'] = work.loc[error_df.index, 'cde_type'].map(norm_cde_type).values
            if 'equipment_status_code' in work.columns:
                error_df['LOOKUP_EQUIPMENT_STATUS'] = work.loc[error_df.index, 'equipment_status_code'].map(norm_equipment_status).values
            error_df['DQ_RULE_CHECK_COLUMNS'] = (
                f'Completeness: AUSP_EQUIPMENT ATINN={atinn} → {logical} via {val_col}'
                + ('; cooler scope (model+COOLER+status+!7%)' if require_scope else '')
                + ('; value from ATLFV' if atinn == '52' else '')
            )

        is_suspicious = self._check_if_suspicious(rule_code, error_count, total_rows)
        if save_result:
            rule_info = {
                'rule_code': rule_code,
                'rule_description': rule.get('rule_description', 'Unknown rule'),
                'quality_category': rule.get('quality_category', 'Completeness'),
                'table_name': table_name,
                'original_column': rule.get('column_name_checked', pivot_name),
                'matched_column': val_col,
            }
            if self._parallel_lock:
                with self._parallel_lock:
                    self._save_rule_result(rule_info, total_rows, error_count, 0, timestamp, is_suspicious)
                    if error_df is not None and not error_df.empty:
                        self._save_rule_error_with_limit(rule_code, table_name, error_df, error_count, is_suspicious, total_rows=total_rows)
            else:
                self._save_rule_result(rule_info, total_rows, error_count, 0, timestamp, is_suspicious)
                if error_df is not None and not error_df.empty:
                    self._save_rule_error_with_limit(rule_code, table_name, error_df, error_count, is_suspicious, total_rows=total_rows)
        elif error_df is not None and not error_df.empty:
            self._save_rule_error_with_limit(rule_code, table_name, error_df, error_count, is_suspicious, total_rows=total_rows)
        print(f'      [RESULT] {rule_code}: evaluated={total_rows:,}, errors={error_count:,}')
        return (error_count, total_rows)

    def _process_equipment_field_completeness(self, rule_code, df, table_name, rule, save_result, timestamp):
        """
        RCCOMP_386.1 / 387.1 / 389.1 / 388.1 — только заполненность поля.
        Не Conformity/format/matrix: после cooler scope → empty(field) = error.
        """
        col_hint, logical = self.EQUIPMENT_FIELD_COMPLETENESS_RULES[rule_code]
        work, skip = self._scope_vequi_cooler_population(df, rule_code)
        if skip:
            self._log_skipped_rule(rule, table_name, skip, timestamp)
            return (0, 0)

        field_col = self._find_col_by_names(work, (col_hint, logical, rule.get('column_name_checked') or col_hint))
        if not field_col or field_col not in work.columns:
            self._log_skipped_rule(
                rule, table_name,
                f'{rule_code}: колонка {col_hint} ({logical}) не найдена в V_EQUI (cols: {list(work.columns)[:12]})',
                timestamp,
            )
            return (0, 0)

        empty_mask = work[field_col].apply(self._equipment_field_is_empty)
        total_rows = len(work)
        error_count = int(empty_mask.sum())
        print(
            f'      [COMPLETENESS] {rule_code}: поле [{field_col}] ({logical}) — '
            f'пусто={error_count:,} / оценено={total_rows:,} (только cooler scope)'
        )

        validator = CompletenessValidator({
            'rule_code': rule_code,
            'rule_description': rule.get('rule_description', ''),
            'quality_category': 'Completeness',
            'table_name': table_name,
            'matched_column': field_col,
            'original_column': col_hint,
        })
        err_desc = f'Missing value in column {field_col} ({logical})'
        error_df = validator._prepare_error_dataframe(work, empty_mask, 'COMPLETENESS', err_desc) if error_count > 0 else None
        if error_df is not None and not error_df.empty:
            error_df['LOOKUP_CDE_TYPE'] = work.loc[error_df.index, 'cde_type'].map(norm_cde_type).values
            error_df['LOOKUP_EQUIPMENT_STATUS'] = work.loc[error_df.index, 'equipment_status_code'].map(norm_equipment_status).values
            error_df['DQ_RULE_CHECK_COLUMNS'] = (
                f'Completeness only: V_EQUI.[{field_col}] IS NULL '
                f'(after cde_type=AUSP ATINN=24 COOLER + JEST/TJ30T status scope). '
                f'No format/matrix checks.'
            )

        is_suspicious = self._check_if_suspicious(rule_code, error_count, total_rows)
        if save_result:
            rule_info = {
                'rule_code': rule_code,
                'rule_description': rule.get('rule_description', 'Unknown rule'),
                'quality_category': 'Completeness',
                'table_name': table_name,
                'original_column': col_hint,
                'matched_column': field_col,
            }
            if self._parallel_lock:
                with self._parallel_lock:
                    self._save_rule_result(rule_info, total_rows, error_count, 0, timestamp, is_suspicious)
                    if error_df is not None and not error_df.empty:
                        self._save_rule_error_with_limit(rule_code, table_name, error_df, error_count, is_suspicious, total_rows=total_rows)
            else:
                self._save_rule_result(rule_info, total_rows, error_count, 0, timestamp, is_suspicious)
                if error_df is not None and not error_df.empty:
                    self._save_rule_error_with_limit(rule_code, table_name, error_df, error_count, is_suspicious, total_rows=total_rows)
        elif error_df is not None and not error_df.empty:
            self._save_rule_error_with_limit(rule_code, table_name, error_df, error_count, is_suspicious, total_rows=total_rows)
        print(f'      [RESULT] {rule_code}: evaluated={total_rows:,}, missing={error_count:,}')
        return (error_count, total_rows)

    def _process_equipment_field_date_format(self, rule_code, df, table_name, rule, save_result, timestamp):
        """
        RCCONF_386.1 / 387.1 — Data Format for cooler dates.
        IF date IS NULL OR not cooler-scope THEN '' (skip).
        ELSE IF has date format THEN '1' ELSE '0'.
        """
        from utils.sap_date_format import is_valid_sap_date_value

        col_hint, logical = self.EQUIPMENT_FIELD_DATE_FORMAT_RULES[rule_code]
        work, skip = self._scope_vequi_cooler_population(df, rule_code)
        if skip:
            self._log_skipped_rule(rule, table_name, skip, timestamp)
            return (0, 0)

        # Exact SAP name first — avoid fuzzy match picking wrong date column
        upper_map = {str(c).strip().upper(): c for c in work.columns}
        field_col = upper_map.get(str(col_hint).strip().upper())
        if not field_col:
            field_col = self._find_col_by_names(work, (col_hint, logical, rule.get('column_name_checked') or col_hint))
        if not field_col or field_col not in work.columns:
            self._log_skipped_rule(
                rule, table_name,
                f'{rule_code}: колонка {col_hint} ({logical}) не найдена в V_EQUI (cols: {list(work.columns)[:12]})',
                timestamp,
            )
            return (0, 0)
        print(f'      [FORMAT] {rule_code}: check column=[{field_col}] (hint={col_hint})')

        empty_mask = work[field_col].apply(self._equipment_date_is_null_like)
        filled = work.loc[~empty_mask].copy()
        n_skip_empty = int(empty_mask.sum())
        total_rows = len(filled)
        print(
            f'      [FORMAT] {rule_code}: поле [{field_col}] ({logical}) — '
            f'filled={total_rows:,}, empty_skip={n_skip_empty:,} / cooler_scope={len(work):,}'
        )
        if total_rows == 0:
            self._log_skipped_rule(
                rule, table_name,
                f'{rule_code}: в cooler scope нет заполненных {col_hint} (пустые = skip по ТЗ)',
                timestamp,
            )
            return (0, 0)

        ok_mask = filled[field_col].apply(is_valid_sap_date_value)
        error_mask = ~ok_mask
        error_count = int(error_mask.sum())
        if error_count > 0:
            sample = filled.loc[error_mask, field_col].head(5).tolist()
            print(f'      [FORMAT] {rule_code}: sample invalid {field_col}: {sample!r}')
        print(
            f'      [FORMAT] {rule_code}: invalid_date={error_count:,} / evaluated={total_rows:,} '
            f'(empty {col_hint} not errors)'
        )

        validator = ConformityValidator({
            'rule_code': rule_code,
            'rule_description': rule.get('rule_description', ''),
            'quality_category': 'Conformity',
            'table_name': table_name,
            'matched_column': field_col,
            'original_column': col_hint,
        })
        err_desc = (
            f'Invalid date format in {field_col} ({logical}). '
            f'Expected SAP YYYYMMDD / ISO / DD.MM.YYYY calendar date. Empty values are out of scope.'
        )
        error_df = validator._prepare_error_dataframe(filled, error_mask, 'CONFORMITY', err_desc) if error_count > 0 else None
        if error_df is not None and not error_df.empty:
            error_df['LOOKUP_CDE_TYPE'] = filled.loc[error_df.index, 'cde_type'].map(norm_cde_type).values
            error_df['LOOKUP_EQUIPMENT_STATUS'] = filled.loc[error_df.index, 'equipment_status_code'].map(norm_equipment_status).values
            error_df['DQ_RULE_CHECK_COLUMNS'] = (
                f'Data Format only: V_EQUI.[{field_col}] has date format '
                f'(after cde_type=AUSP ATINN=24 COOLER + JEST/TJ30T status). '
                f'NULL/empty/{col_hint}=00000000 → skip (not error).'
            )

        is_suspicious = self._check_if_suspicious(rule_code, error_count, total_rows)
        if save_result:
            rule_info = {
                'rule_code': rule_code,
                'rule_description': rule.get('rule_description', 'Unknown rule'),
                'quality_category': 'Conformity',
                'table_name': table_name,
                'original_column': col_hint,
                'matched_column': field_col,
            }
            if self._parallel_lock:
                with self._parallel_lock:
                    self._save_rule_result(rule_info, total_rows, error_count, 0, timestamp, is_suspicious)
                    if error_df is not None and not error_df.empty:
                        self._save_rule_error_with_limit(rule_code, table_name, error_df, error_count, is_suspicious, total_rows=total_rows)
            else:
                self._save_rule_result(rule_info, total_rows, error_count, 0, timestamp, is_suspicious)
                if error_df is not None and not error_df.empty:
                    self._save_rule_error_with_limit(rule_code, table_name, error_df, error_count, is_suspicious, total_rows=total_rows)
        elif error_df is not None and not error_df.empty:
            self._save_rule_error_with_limit(rule_code, table_name, error_df, error_count, is_suspicious, total_rows=total_rows)
        print(f'      [RESULT] {rule_code}: evaluated={total_rows:,}, invalid_format={error_count:,}')
        return (error_count, total_rows)

    def _process_equipment_field_date_past(self, rule_code, df, table_name, rule, save_result, timestamp):
        """
        RCCONF_386.2 — Install Date in past (cooler scope + empty skip).
        RCCONF_387.2 — Acquisition Date in past (empty skip only; no cooler/status in TZ).
        ELSE IF date < sysdate THEN '1' ELSE '0'. Unparseable filled → fail.
        """
        from datetime import date as date_cls
        from utils.sap_date_format import parse_sap_date_to_date

        meta = self.EQUIPMENT_FIELD_DATE_PAST_RULES[rule_code]
        col_hint = meta['col']
        logical = meta['logical']
        require_cooler = bool(meta.get('require_cooler_scope'))

        if require_cooler:
            work, skip = self._scope_vequi_cooler_population(df, rule_code)
            if skip:
                self._log_skipped_rule(rule, table_name, skip, timestamp)
                return (0, 0)
            scope_label = 'cooler_scope'
        else:
            work = df.copy() if df is not None else pd.DataFrame()
            if work.empty:
                self._log_skipped_rule(rule, table_name, f'{rule_code}: V_EQUI пуста', timestamp)
                return (0, 0)
            # dm_customer_equipment population (DATBI/KUNDE/SPRAS), without cooler/status
            dm = self._get_vequi_dm_frame()
            equnr_col = self._find_col_by_names(work, ('EQUNR', 'Equipment'))
            if dm is not None and not dm.empty and equnr_col:
                dm_eq = self._find_col_by_names(dm, ('EQUNR', 'Equipment'))
                if dm_eq:
                    allowed = set(dm[dm_eq].apply(self._norm_equipment_join_key).tolist())
                    keys = work[equnr_col].apply(self._norm_equipment_join_key)
                    before = len(work)
                    work = work.loc[keys.isin(allowed)].copy()
                    print(f'      [FILTER] {rule_code}: V_EQUI dm (DATBI/KUNDE/SPRAS) -> {len(work):,}/{before:,}')
                    if work.empty:
                        self._log_skipped_rule(
                            rule, table_name,
                            f'{rule_code}: нет строк V_EQUI после dm_customer_equipment',
                            timestamp,
                        )
                        return (0, 0)
            scope_label = 'dm_vequi (no cooler filter)'

        upper_map = {str(c).strip().upper(): c for c in work.columns}
        field_col = upper_map.get(str(col_hint).strip().upper())
        if not field_col:
            field_col = self._find_col_by_names(work, (col_hint, logical, rule.get('column_name_checked') or col_hint))
        if not field_col or field_col not in work.columns:
            self._log_skipped_rule(
                rule, table_name,
                f'{rule_code}: колонка {col_hint} ({logical}) не найдена в V_EQUI (cols: {list(work.columns)[:12]})',
                timestamp,
            )
            return (0, 0)

        empty_mask = work[field_col].apply(self._equipment_date_is_null_like)
        filled = work.loc[~empty_mask].copy()
        n_skip_empty = int(empty_mask.sum())
        total_rows = len(filled)
        ref_dt = self.reference_datetime
        if ref_dt is None:
            today = date_cls.today()
        elif hasattr(ref_dt, 'date'):
            today = ref_dt.date()
        else:
            today = ref_dt
        print(
            f'      [PAST] {rule_code}: поле [{field_col}] ({logical}) — '
            f'filled={total_rows:,}, empty_skip={n_skip_empty:,} / {scope_label}={len(work):,}, '
            f'sysdate={today.isoformat()}'
        )
        if total_rows == 0:
            self._log_skipped_rule(
                rule, table_name,
                f'{rule_code}: нет заполненных {col_hint} (пустые = skip по ТЗ)',
                timestamp,
            )
            return (0, 0)

        parsed = filled[field_col].apply(parse_sap_date_to_date)
        ok_mask = parsed.apply(lambda d: d is not None and d < today)
        error_mask = ~ok_mask
        error_count = int(error_mask.sum())
        if error_count > 0:
            sample = filled.loc[error_mask, field_col].head(5).tolist()
            print(f'      [PAST] {rule_code}: sample not-in-past {field_col}: {sample!r}')
        print(
            f'      [PAST] {rule_code}: not_in_past_or_invalid={error_count:,} / evaluated={total_rows:,} '
            f'(empty {col_hint} not errors)'
        )

        validator = ConformityValidator({
            'rule_code': rule_code,
            'rule_description': rule.get('rule_description', ''),
            'quality_category': 'Conformity',
            'table_name': table_name,
            'matched_column': field_col,
            'original_column': col_hint,
        })
        err_desc = (
            f'{logical} ({field_col}) must be before sysdate ({today.isoformat()}). '
            f'Empty values are out of scope.'
        )
        error_df = validator._prepare_error_dataframe(filled, error_mask, 'CONFORMITY', err_desc) if error_count > 0 else None
        if error_df is not None and not error_df.empty:
            if require_cooler and 'cde_type' in filled.columns:
                error_df['LOOKUP_CDE_TYPE'] = filled.loc[error_df.index, 'cde_type'].map(norm_cde_type).values
            if require_cooler and 'equipment_status_code' in filled.columns:
                error_df['LOOKUP_EQUIPMENT_STATUS'] = filled.loc[error_df.index, 'equipment_status_code'].map(norm_equipment_status).values
            scope_note = (
                'cooler scope ATINN24+status'
                if require_cooler
                else 'no cooler/status filter (TZ: only IS NULL → skip)'
            )
            error_df['DQ_RULE_CHECK_COLUMNS'] = (
                f'Past date: V_EQUI.[{field_col}] < sysdate={today.isoformat()} ({scope_note}). '
                f'NULL/empty/{col_hint}=00000000 → skip.'
            )

        is_suspicious = self._check_if_suspicious(rule_code, error_count, total_rows)
        if save_result:
            rule_info = {
                'rule_code': rule_code,
                'rule_description': rule.get('rule_description', 'Unknown rule'),
                'quality_category': 'Conformity',
                'table_name': table_name,
                'original_column': col_hint,
                'matched_column': field_col,
            }
            if self._parallel_lock:
                with self._parallel_lock:
                    self._save_rule_result(rule_info, total_rows, error_count, 0, timestamp, is_suspicious)
                    if error_df is not None and not error_df.empty:
                        self._save_rule_error_with_limit(rule_code, table_name, error_df, error_count, is_suspicious, total_rows=total_rows)
            else:
                self._save_rule_result(rule_info, total_rows, error_count, 0, timestamp, is_suspicious)
                if error_df is not None and not error_df.empty:
                    self._save_rule_error_with_limit(rule_code, table_name, error_df, error_count, is_suspicious, total_rows=total_rows)
        elif error_df is not None and not error_df.empty:
            self._save_rule_error_with_limit(rule_code, table_name, error_df, error_count, is_suspicious, total_rows=total_rows)
        print(f'      [RESULT] {rule_code}: evaluated={total_rows:,}, not_in_past={error_count:,}')
        return (error_count, total_rows)

    def _process_equipment_alphanumeric_content(self, rule_code, df, table_name, rule, save_result, timestamp):
        """
        RCCONF_389.1 / 388.1 — IF empty or not cooler-scope THEN ''.
        ELSE IF value includes letters or numeric values THEN '1' ELSE '0'.
        """
        col_hint, logical = self.EQUIPMENT_ALPHANUMERIC_CONTENT_RULES[rule_code]
        work, skip = self._scope_vequi_cooler_population(df, rule_code)
        if skip:
            self._log_skipped_rule(rule, table_name, skip, timestamp)
            return (0, 0)

        upper_map = {str(c).strip().upper(): c for c in work.columns}
        field_col = upper_map.get(str(col_hint).strip().upper())
        if not field_col:
            field_col = self._find_col_by_names(
                work, (col_hint, logical, rule.get('column_name_checked') or col_hint)
            )
        if not field_col or field_col not in work.columns:
            self._log_skipped_rule(
                rule, table_name,
                f'{rule_code}: колонка {col_hint} ({logical}) не найдена (cols: {list(work.columns)[:12]})',
                timestamp,
            )
            return (0, 0)

        empty_mask = work[field_col].apply(self._equipment_text_is_empty)
        filled = work.loc[~empty_mask].copy()
        n_skip_empty = int(empty_mask.sum())
        total_rows = len(filled)
        print(
            f'      [ALNUM] {rule_code}: [{field_col}] ({logical}) — '
            f'filled={total_rows:,}, empty_skip={n_skip_empty:,} / cooler_scope={len(work):,}'
        )
        if total_rows == 0:
            self._log_skipped_rule(
                rule, table_name,
                f'{rule_code}: в cooler scope нет заполненных {col_hint} (пустые = skip по ТЗ)',
                timestamp,
            )
            return (0, 0)

        texts = filled[field_col].astype(str)
        has_alnum = texts.str.contains(r'[0-9A-Za-zА-Яа-яЁё]', regex=True, na=False)
        error_mask = ~has_alnum
        error_count = int(error_mask.sum())
        if error_count > 0:
            sample = filled.loc[error_mask, field_col].head(5).tolist()
            print(f'      [ALNUM] {rule_code}: sample without letters/digits: {sample!r}')
        print(f'      [ALNUM] {rule_code}: no_alnum={error_count:,} / evaluated={total_rows:,} (empty not errors)')

        validator = ConformityValidator({
            'rule_code': rule_code,
            'rule_description': rule.get('rule_description', ''),
            'quality_category': 'Conformity',
            'table_name': table_name,
            'matched_column': field_col,
            'original_column': col_hint,
        })
        err_desc = (
            f'{logical} ({field_col}) must include letters or numeric values. '
            f'Empty values are out of scope.'
        )
        error_df = validator._prepare_error_dataframe(filled, error_mask, 'CONFORMITY', err_desc) if error_count > 0 else None
        if error_df is not None and not error_df.empty:
            error_df['LOOKUP_CDE_TYPE'] = filled.loc[error_df.index, 'cde_type'].map(norm_cde_type).values
            error_df['LOOKUP_EQUIPMENT_STATUS'] = filled.loc[error_df.index, 'equipment_status_code'].map(norm_equipment_status).values
            error_df['DQ_RULE_CHECK_COLUMNS'] = (
                f'Alphanumeric content: V_EQUI.[{field_col}] must include letter or digit '
                f'(cooler scope). NULL/empty → skip. (Title may say upper-case; TZ is alnum.)'
            )

        is_suspicious = self._check_if_suspicious(rule_code, error_count, total_rows)
        if save_result:
            rule_info = {
                'rule_code': rule_code,
                'rule_description': rule.get('rule_description', 'Unknown rule'),
                'quality_category': 'Conformity',
                'table_name': table_name,
                'original_column': col_hint,
                'matched_column': field_col,
            }
            if self._parallel_lock:
                with self._parallel_lock:
                    self._save_rule_result(rule_info, total_rows, error_count, 0, timestamp, is_suspicious)
                    if error_df is not None and not error_df.empty:
                        self._save_rule_error_with_limit(rule_code, table_name, error_df, error_count, is_suspicious, total_rows=total_rows)
            else:
                self._save_rule_result(rule_info, total_rows, error_count, 0, timestamp, is_suspicious)
                if error_df is not None and not error_df.empty:
                    self._save_rule_error_with_limit(rule_code, table_name, error_df, error_count, is_suspicious, total_rows=total_rows)
        elif error_df is not None and not error_df.empty:
            self._save_rule_error_with_limit(rule_code, table_name, error_df, error_count, is_suspicious, total_rows=total_rows)
        print(f'      [RESULT] {rule_code}: evaluated={total_rows:,}, no_alnum={error_count:,}')
        return (error_count, total_rows)

    def _equipment_text_is_empty(self, v) -> bool:
        """Empty text field (EQKTX): NULL/blank only — do not treat '0' as empty description."""
        if v is None:
            return True
        try:
            if pd.isna(v):
                return True
        except Exception:
            pass
        s = str(v).replace('\ufeff', '').replace('\xa0', ' ').strip()
        if not s or s.lower() in ('none', 'null', 'nan', '<na>', 'nat', 'n/a', 'na'):
            return True
        if s in ('-', '.', '/', '\\', '--', '...'):
            return True
        return False

    def _process_equipment_spelling_special_chars(self, rule_code, df, table_name, rule, save_result, timestamp):
        col_hint, logical = self.EQUIPMENT_SPELLING_SPECIAL_CHARS_RULES[rule_code]
        work, skip = self._scope_vequi_cooler_population(df, rule_code)
        if skip:
            self._log_skipped_rule(rule, table_name, skip, timestamp)
            return (0, 0)

        upper_map = {str(c).strip().upper(): c for c in work.columns}
        field_col = upper_map.get(str(col_hint).strip().upper())
        if not field_col:
            field_col = self._find_col_by_names(
                work, (col_hint, logical, rule.get('column_name_checked') or col_hint)
            )
        if not field_col or field_col not in work.columns:
            self._log_skipped_rule(
                rule, table_name,
                f'{rule_code}: колонка {col_hint} ({logical}) не найдена (cols: {list(work.columns)[:12]})',
                timestamp,
            )
            return (0, 0)

        empty_mask = work[field_col].apply(self._equipment_text_is_empty)
        filled = work.loc[~empty_mask].copy()
        n_skip_empty = int(empty_mask.sum())
        print(
            f'      [SPELL] {rule_code}: [{field_col}] — '
            f'filled={len(filled):,}, empty_skip={n_skip_empty:,} / cooler_scope={len(work):,}'
        )
        if filled.empty:
            self._log_skipped_rule(
                rule, table_name,
                f'{rule_code}: в cooler scope нет заполненных {col_hint} (пустые = skip по ТЗ)',
                timestamp,
            )
            return (0, 0)

        validator = AdvancedSpecialCharactersValidator({
            'rule_code': rule_code,
            'rule_description': rule.get('rule_description', ''),
            'quality_category': 'Conformity',
            'table_name': table_name,
            'matched_column': field_col,
            'original_column': col_hint,
        })
        total_rows, error_count, error_df = validator.validate(
            filled, field_col, technical_definition=rule.get('technical_definition'), rule_code=rule_code
        )
        total_rows = int(total_rows or 0)
        error_count = int(error_count or 0)
        print(f'      [SPELL] {rule_code}: invalid={error_count:,} / evaluated={total_rows:,} (empty {col_hint} not errors)')

        if error_df is not None and not error_df.empty:
            error_df = error_df.copy()
            if 'cde_type' in filled.columns:
                error_df['LOOKUP_CDE_TYPE'] = filled.loc[error_df.index, 'cde_type'].map(norm_cde_type).values
            if 'equipment_status_code' in filled.columns:
                error_df['LOOKUP_EQUIPMENT_STATUS'] = filled.loc[error_df.index, 'equipment_status_code'].map(norm_equipment_status).values
            error_df['DQ_RULE_CHECK_COLUMNS'] = (
                f'Spelling: V_EQUI.[{field_col}] special chars / consecutive / quotes / brackets '
                f'(cooler scope ATINN24+status). NULL/empty {col_hint} → skip.'
            )

        is_suspicious = self._check_if_suspicious(rule_code, error_count, total_rows)
        if save_result:
            rule_info = {
                'rule_code': rule_code,
                'rule_description': rule.get('rule_description', 'Unknown rule'),
                'quality_category': 'Conformity',
                'table_name': table_name,
                'original_column': col_hint,
                'matched_column': field_col,
            }
            if self._parallel_lock:
                with self._parallel_lock:
                    self._save_rule_result(rule_info, total_rows, error_count, 0, timestamp, is_suspicious)
                    if error_df is not None and not error_df.empty:
                        self._save_rule_error_with_limit(rule_code, table_name, error_df, error_count, is_suspicious, total_rows=total_rows)
            else:
                self._save_rule_result(rule_info, total_rows, error_count, 0, timestamp, is_suspicious)
                if error_df is not None and not error_df.empty:
                    self._save_rule_error_with_limit(rule_code, table_name, error_df, error_count, is_suspicious, total_rows=total_rows)
        elif error_df is not None and not error_df.empty:
            self._save_rule_error_with_limit(rule_code, table_name, error_df, error_count, is_suspicious, total_rows=total_rows)
        print(f'      [RESULT] {rule_code}: evaluated={total_rows:,}, invalid_spelling={error_count:,}')
        return (error_count, total_rows)

    def _material_error_description_lookup(self) -> dict:
        cached = getattr(self, '_material_error_makt_lookup', None)
        if cached is not None:
            return cached
        mm = self.memory_manager
        if mm is not None and hasattr(mm, 'ensure_table_loaded'):
            mm.ensure_table_loaded('MAKT', reload_if_empty=True)
        makt = self._get_table_for_rules('MAKT')
        from utils.material_rule_evaluator import material_description_lookup
        lookup = material_description_lookup(makt)
        self._material_error_makt_lookup = lookup
        if lookup:
            print(f'      [CACHE] название материала для ошибок: {len(lookup):,} MATNR')
        else:
            print('      [WARN] MAKT: нет английского MAKTX — в ошибках материалов не будет названия')
        return lookup

    def _attach_material_description_to_error_df(self, error_df):
        if error_df is None or getattr(error_df, 'empty', True):
            return error_df
        from utils.material_rule_evaluator import attach_material_description_to_errors
        return attach_material_description_to_errors(error_df, self._material_error_description_lookup())

    def _get_makt_english_by_matnr(self) -> dict:
        cached = getattr(self, '_makt_en_by_matnr', None)
        if cached is not None:
            return cached
        with self._equipment_lookup_lock:
            cached = getattr(self, '_makt_en_by_matnr', None)
            if cached is not None:
                return cached
            return self._build_makt_english_by_matnr()

    def _build_makt_english_by_matnr(self) -> dict:
        mm = self.memory_manager
        if mm is not None and hasattr(mm, 'ensure_table_loaded'):
            mm.ensure_table_loaded('MAKT', reload_if_empty=True)
        makt = mm.get_table('MAKT') if mm is not None else None
        out = {}
        if makt is None or makt.empty:
            print('      [WARN] MAKT пуста — RCCONF_388.3 не сможет сравнить EQKTX с MAKTX')
            self._makt_en_by_matnr = out
            return out
        spras = self._find_col_by_names(makt, ('SPRAS', 'LANGU', 'LANGUAGE'))
        maktx = self._find_col_by_names(makt, ('MAKTX', 'material_description'))
        matnr = self._find_col_by_names(makt, ('MATNR', 'MATERIAL', 'material_code'))
        if not maktx or not matnr:
            print(f'      [WARN] MAKT: нет MATNR/MAKTX (cols: {list(makt.columns)[:12]})')
            self._makt_en_by_matnr = out
            return out
        work = makt
        if spras:
            lang = work[spras].astype(str).str.strip().str.upper()
            english = work.loc[lang.eq('E') | lang.eq('EN')]
            if not english.empty:
                work = english
        for m, t in zip(work[matnr].tolist(), work[maktx].tolist()):
            k = ltrim_zeros(m)
            if not k or k in out:
                continue
            out[k] = '' if t is None else str(t).replace('\ufeff', '').replace('\xa0', ' ').strip()
        self._makt_en_by_matnr = out
        print(f'      [CACHE] MAKT SPRAS=E: {len(out):,} MATNR')
        return out

    def _process_equipment_eqktx_vs_makt(self, rule_code, df, table_name, rule, save_result, timestamp):
        work, skip = self._scope_vequi_cooler_population(df, rule_code)
        if skip:
            self._log_skipped_rule(rule, table_name, skip, timestamp)
            return (0, 0)
        work = self._attach_equipment_vequi_kna1_attrs(work, table_name, rule_code, key_candidates=('EQUNR', 'OBJNR'))
        model_col = self._find_col_by_names(work, ('equipment_model', 'TYPBZ', 'equimpment_model'))
        if model_col:
            work = work.loc[~work[model_col].map(self._equipment_text_is_empty)].copy()
        ag_col = self._find_account_group_column(work)
        if ag_col:
            before_ag = len(work)
            work = work.loc[~work[ag_col].map(account_group_like_7pct)].copy()
            print(f'      [FILTER] {rule_code}: account_group NOT LIKE 7% -> {len(work):,}/{before_ag:,}')
        if work.empty:
            self._log_skipped_rule(
                rule, table_name,
                f'{rule_code}: нет cooler-строк после model/KTOKD 7%',
                timestamp,
            )
            return (0, 0)

        eqktx_col = self._find_col_by_names(
            work, ('EQKTX', 'equipment_description', rule.get('column_name_checked') or 'EQKTX')
        )
        if not eqktx_col:
            self._log_skipped_rule(
                rule, table_name,
                f'{rule_code}: колонка EQKTX не найдена (cols: {list(work.columns)[:12]})',
                timestamp,
            )
            return (0, 0)
        matnr_col = self._find_col_by_names(work, ('matnr', 'MATNR', 'MZATNR', 'MATERIAL'))
        if not matnr_col:
            self._log_skipped_rule(rule, table_name, f'{rule_code}: нет MATNR на V_EQUI для join MAKT', timestamp)
            return (0, 0)

        makt_map = self._get_makt_english_by_matnr()
        if not makt_map:
            self._log_skipped_rule(rule, table_name, f'{rule_code}: MAKT SPRAS=E пуста', timestamp)
            return (0, 0)

        work = work.copy()
        work['LOOKUP_MATERIAL_DESCRIPTION'] = [
            makt_map.get(ltrim_zeros(v)) or makt_map.get(str(v or '').strip()) or ''
            for v in work[matnr_col].tolist()
        ]
        eq_txt = work[eqktx_col].map(lambda v: '' if self._equipment_text_is_empty(v) else str(v).replace('\ufeff', '').replace('\xa0', ' ').strip())
        mat_txt = work['LOOKUP_MATERIAL_DESCRIPTION'].astype(str)
        ok_mask = eq_txt.eq(mat_txt)
        error_mask = ~ok_mask
        total_rows = int(len(work))
        error_count = int(error_mask.sum())
        print(f'      [CHECK] {rule_code}: EQKTX vs MAKT.MAKTX evaluated={total_rows:,}, mismatch={error_count:,}')

        validator = ConformityValidator({
            'rule_code': rule_code,
            'rule_description': rule.get('rule_description', ''),
            'quality_category': 'Conformity',
            'table_name': table_name,
            'matched_column': eqktx_col,
            'original_column': 'EQKTX',
        })
        err_desc = 'Equipment description (EQKTX) must equal material description (MAKT.MAKTX SPRAS=E).'
        error_df = validator._prepare_error_dataframe(work, error_mask, 'CONFORMITY', err_desc) if error_count > 0 else None
        if error_df is not None and not error_df.empty:
            error_df = error_df.copy()
            if 'cde_type' in work.columns:
                error_df['LOOKUP_CDE_TYPE'] = work.loc[error_df.index, 'cde_type'].map(norm_cde_type).values
            if 'equipment_status_code' in work.columns:
                error_df['LOOKUP_EQUIPMENT_STATUS'] = work.loc[error_df.index, 'equipment_status_code'].map(norm_equipment_status).values
            error_df['LOOKUP_MATERIAL_DESCRIPTION'] = work.loc[error_df.index, 'LOOKUP_MATERIAL_DESCRIPTION'].values
            checked_cols = [c for c in (eqktx_col, 'LOOKUP_MATERIAL_DESCRIPTION') if c in error_df.columns]
            error_df['DQ_COLUMN_CHECKED'] = ','.join(checked_cols)
            error_df['DQ_RULE_CHECK_COLUMNS'] = (
                'Consistency: V_EQUI.EQKTX = MAKT.MAKTX (SPRAS=E) via V_EQUI.MATNR. '
                'Cooler scope ATINN24+status, model filled, KTOKD not 7%.'
            )

        is_suspicious = self._check_if_suspicious(rule_code, error_count, total_rows)
        if save_result:
            rule_info = {
                'rule_code': rule_code,
                'rule_description': rule.get('rule_description', 'Unknown rule'),
                'quality_category': 'Conformity',
                'table_name': table_name,
                'original_column': 'EQKTX',
                'matched_column': eqktx_col,
            }
            if self._parallel_lock:
                with self._parallel_lock:
                    self._save_rule_result(rule_info, total_rows, error_count, 0, timestamp, is_suspicious)
                    if error_df is not None and not error_df.empty:
                        self._save_rule_error_with_limit(rule_code, table_name, error_df, error_count, is_suspicious, total_rows=total_rows)
            else:
                self._save_rule_result(rule_info, total_rows, error_count, 0, timestamp, is_suspicious)
                if error_df is not None and not error_df.empty:
                    self._save_rule_error_with_limit(rule_code, table_name, error_df, error_count, is_suspicious, total_rows=total_rows)
        elif error_df is not None and not error_df.empty:
            self._save_rule_error_with_limit(rule_code, table_name, error_df, error_count, is_suspicious, total_rows=total_rows)
        print(f'      [RESULT] {rule_code}: evaluated={total_rows:,}, mismatch={error_count:,}')
        return (error_count, total_rows)

    def _process_equipment_cooler_status_matrix(self, rule_code, df, table_name, rule, save_result, timestamp):
        """RCCONF_342.1 / 342.2: dm path JEST(INACT!=X)+TJ30T × V_EQUI.KUNDE → KNA1.AUFSD."""
        allowed, no_cooler, matrix_path = load_cooler_status_matrix()
        if not allowed and not no_cooler:
            self._log_skipped_rule(rule, table_name, 'conf_order_block_cooler_status.json не найден или пуст', timestamp)
            return (0, 0)

        inact_col = self._find_col_by_names(df, ('INACT', 'INACTIVE'))
        work = filter_jest_dm(df, inact_col=inact_col)
        if work.empty:
            self._log_skipped_rule(rule, table_name, f'{rule_code}: нет активных JEST (INACT!=X)', timestamp)
            return (0, 0)

        work = self._attach_equipment_vequi_kna1_attrs(work, table_name, rule_code, key_candidates=('OBJNR', 'EQUNR'))
        stat_col = self._find_col_by_names(work, ('STAT', 'STATUS', 'ESTAT', rule.get('column_name_checked') or 'STAT'))
        if not stat_col:
            self._log_skipped_rule(rule, table_name, f'{rule_code}: не найдена колонка STAT', timestamp)
            return (0, 0)
        work['equipment_status_code'] = self._map_jest_stat_to_status_code(work[stat_col])
        status_col = 'equipment_status_code'

        ob_col = self._find_order_block_column(work) or 'central_order_block_code'
        if ob_col not in work.columns:
            work['central_order_block_code'] = ''
            ob_col = 'central_order_block_code'
        ag_col = self._find_account_group_column(work)
        if 'equipment_model' not in work.columns or 'cde_type' not in work.columns:
            self._log_skipped_rule(rule, table_name, f'{rule_code}: не удалось присоединить V_EQUI.TYPBZ / cde_type(ATINN24)', timestamp)
            return (0, 0)
        if not ag_col:
            self._log_skipped_rule(rule, table_name, f'{rule_code}: не найден account_group_code (KNA1.KTOKD via V_EQUI.KUNDE)', timestamp)
            return (0, 0)

        print(f'      [DEBUG] {rule_code}: dm_customer_equipment joins; matrix={matrix_path}')
        print(f'      [DEBUG] {rule_code}: status=TJ30T.TXT04 via JEST.[{stat_col}], block={ob_col}, ag={ag_col}')

        n_jest_in = len(df)
        n_active = len(work)
        vequi_hit = int(sum(
            1 for v in work['equipment_model'].tolist()
            if str(v or '').strip() not in ('', 'nan', 'None', 'NaN', '<NA>')
        ))
        tj_map_n = len(self._get_tj30t_estat_txt04_map() or {})
        results = []
        skip_reasons = []
        for idx in work.index:
            model = work.at[idx, 'equipment_model']
            cde = work.at[idx, 'cde_type']
            status = work.at[idx, status_col]
            ag = work.at[idx, ag_col]
            block = work.at[idx, ob_col]
            why = cooler_scope_skip_reason(model=model, cde_type=cde, status=status, account_group=ag, require_model=True)
            if why:
                skip_reasons.append(why)
                results.append(None)
                continue
            if rule_code == 'RCCONF_342.2':
                results.append(eval_rcconf_342_2(block, no_cooler, status))
            else:
                results.append(eval_rcconf_342_1(block, status, allowed, no_cooler))

        result_s = pd.Series(results, index=work.index, dtype=object)
        evaluated_mask = result_s.notna()
        total_rows = int(evaluated_mask.sum())
        if total_rows == 0:
            extras = (
                f'JEST вход={n_jest_in:,}, после INACT!=X={n_active:,}, '
                f'V_EQUI model заполнен={vequi_hit:,}, TJ30T CSEQ01 map={tj_map_n:,}.'
            )
            msg = self._summarize_cooler_scope_skips(skip_reasons, n_input=n_active, rule_code=rule_code, extras=extras)
            print(f'      [SKIP] {msg}')
            self._log_skipped_rule(rule, table_name, msg, timestamp)
            return (0, 0)
        error_mask = evaluated_mask & (result_s == '0')
        error_count = int(error_mask.sum())

        validator = self._get_validator_for_rule(
            rule.get('rule_description', ''),
            rule.get('quality_category', 'Conformity'),
            {
                'rule_code': rule_code,
                'rule_description': rule.get('rule_description', ''),
                'quality_category': rule.get('quality_category', 'Conformity'),
                'table_name': table_name,
                'matched_column': status_col,
                'original_column': rule.get('column_name_checked', 'STAT'),
            },
        )
        if rule_code == 'RCCONF_342.2':
            err_desc = (
                "Cooler (status != LOST) linked to customer whose central_order_block_code forbids coolers "
                "(allowed_cooler_status='No cooler must be linked to this customer' in conf_order_block_cooler_status). "
                "LOST coolers are excluded from this fail."
            )
        else:
            err_desc = (
                'Invalid combination central_order_block_code × equipment_status_code '
                'vs conf_order_block_cooler_status (or block forbids cooler; LOST is OK on no-cooler blocks).'
            )
        error_df = validator._prepare_error_dataframe(work, error_mask, 'CONFORMITY', err_desc) if error_count > 0 else None
        if error_df is not None and not error_df.empty:
            error_df['LOOKUP_EQUIPMENT_STATUS'] = work.loc[error_df.index, status_col].map(norm_equipment_status).values
            error_df['LOOKUP_JEST_STAT'] = work.loc[error_df.index, stat_col].astype(str).values
            error_df['LOOKUP_ORDER_BLOCK'] = work.loc[error_df.index, ob_col].map(norm_block_code).values
            error_df['LOOKUP_ACCOUNT_GROUP'] = work.loc[error_df.index, ag_col].map(norm_block_code).values
            error_df['LOOKUP_CDE_TYPE'] = work.loc[error_df.index, 'cde_type'].map(norm_cde_type).values
            error_df['LOOKUP_EQUIPMENT_MODEL'] = work.loc[error_df.index, 'equipment_model'].astype(str).values
            error_df['LOOKUP_KUNDE'] = work.loc[error_df.index, 'KUNDE'].astype(str).values if 'KUNDE' in work.columns else ''
            error_df['DQ_RULE_CHECK_COLUMNS'] = (
                f'dm_customer_equipment: JEST.STAT→TJ30T.TXT04 × KNA1.AUFSD via V_EQUI.KUNDE; '
                f'matrix={os.path.basename(matrix_path or "conf_order_block_cooler_status.json")}'
            )
            error_df = self._promote_lookup_columns_in_error_df(error_df)

        is_suspicious = self._check_if_suspicious(rule_code, error_count, total_rows)
        if save_result:
            rule_info = {
                'rule_code': rule_code,
                'rule_description': rule.get('rule_description', 'Unknown rule'),
                'quality_category': rule.get('quality_category', 'Unknown'),
                'table_name': table_name,
                'original_column': rule.get('column_name_checked', 'STAT'),
                'matched_column': status_col,
            }
            if self._parallel_lock:
                with self._parallel_lock:
                    self._save_rule_result(rule_info, total_rows, error_count, 0, timestamp, is_suspicious)
                    if error_df is not None and not error_df.empty:
                        self._save_rule_error_with_limit(rule_code, table_name, error_df, error_count, is_suspicious, total_rows=total_rows)
            else:
                self._save_rule_result(rule_info, total_rows, error_count, 0, timestamp, is_suspicious)
                if error_df is not None and not error_df.empty:
                    self._save_rule_error_with_limit(rule_code, table_name, error_df, error_count, is_suspicious, total_rows=total_rows)
        elif error_df is not None and not error_df.empty:
            self._save_rule_error_with_limit(rule_code, table_name, error_df, error_count, is_suspicious, total_rows=total_rows)
        print(f'      [RESULT] {rule_code}: evaluated={total_rows:,}, errors={error_count:,}')
        return (error_count, total_rows)

    def _pivot_ausp_equipment_by_objek(self, df):
        """Long AUSP_EQUIPMENT -> one row per LTRIM(OBJEK)=CUOBJ with ATINN_24/27/30/52.
        ATINN 52: prefer ATLFV (number_of_doors per DM); others: ATWRT.
        """
        if df is None or df.empty:
            return pd.DataFrame()
        atinn_col, atwrt_col = self._find_ausp_columns(df.columns, self.AUSP_EQUIPMENT_TABLE)
        objek_col = self._find_col_by_names(df, ('OBJEK', 'CUOBJ', 'EQUNR', 'OBJNR', 'Equipment'))
        atlfv_col = self._find_col_by_names(df, ('ATLFV', 'ATFLV'))
        if not atinn_col or not atwrt_col or not objek_col:
            wide_keys = [c for c in df.columns if str(c).upper().startswith('ATINN_')]
            if objek_col and wide_keys:
                out = df.copy()
                out['_eq_key'] = out[objek_col].apply(ltrim_zeros)
                return out
            return pd.DataFrame()
        work = df[[objek_col, atinn_col, atwrt_col] + ([atlfv_col] if atlfv_col else [])].copy()
        work['_atinn'] = work[atinn_col].apply(self._normalize_atinn_for_filter)
        work = work[work['_atinn'].isin(self.AUSP_EQUIPMENT_ATINN)]
        if work.empty:
            return pd.DataFrame()

        def _char_value(row):
            if str(row['_atinn']) == '52' and atlfv_col:
                v = row[atlfv_col]
                s = '' if v is None else str(v).strip()
                if s and s.lower() not in ('none', 'null', 'nan', '<na>'):
                    return v
            return row[atwrt_col]

        work['_val'] = work.apply(_char_value, axis=1)
        work['_col'] = work['_atinn'].map(lambda a: f'ATINN_{a}')
        work['_eq_key'] = work[objek_col].apply(ltrim_zeros)
        pivoted = (
            work.dropna(subset=['_eq_key'])
            .sort_values(['_eq_key', '_col'])
            .drop_duplicates(subset=['_eq_key', '_col'], keep='last')
            .pivot(index='_eq_key', columns='_col', values='_val')
            .reset_index()
        )
        pivoted['OBJEK'] = pivoted['_eq_key']
        return pivoted

    def _process_equipment_door_equivalent_matrix(self, rule_code, df, table_name, rule, save_result, timestamp):
        """RCCONF_278.1: AT30×AT52 via INOB→V_EQUI; status via JEST+TJ30T."""
        matrix, matrix_path = load_door_equivalent_matrix()
        skip_materials, skip_categories, _skip_path = load_door_equivalent_skips()
        if not matrix:
            self._log_skipped_rule(rule, table_name, 'conf_cde_category_door_equivalent.json не найден или пуст', timestamp)
            return (0, 0)

        pivoted = self._pivot_ausp_equipment_by_objek(df)
        if pivoted is None or pivoted.empty:
            self._log_skipped_rule(rule, table_name, f'{rule_code}: не удалось pivot AUSP_EQUIPMENT по OBJEK/ATINN', timestamp)
            return (0, 0)

        cat_col = self._find_col_by_names(pivoted, ('ATINN_30', 'cde_category_code'))
        doors_col = self._find_col_by_names(pivoted, ('ATINN_52', 'number_of_doors'))
        cde_from_ausp = self._find_col_by_names(pivoted, ('ATINN_24', 'cde_type'))
        if not cat_col or not doors_col:
            self._log_skipped_rule(rule, table_name, f'{rule_code}: нет ATINN_30 (category) и/или ATINN_52 (doors) после pivot', timestamp)
            return (0, 0)

        work = self._attach_equipment_vequi_kna1_attrs(
            pivoted, table_name, rule_code, key_candidates=('_eq_key', 'OBJEK'), via_inob=True
        )
        # DM: cde_type = at24.ATWRT — prefer pivot ATINN_24 over V_EQUI attrs
        if cde_from_ausp and cde_from_ausp in work.columns:
            work['cde_type'] = work[cde_from_ausp]
        status_lookup = self._get_jest_status_lookup()
        objnr_s = work['_eq_objnr'] if '_eq_objnr' in work.columns else work.get('_eq_key')
        if objnr_s is None:
            self._log_skipped_rule(rule, table_name, f'{rule_code}: нет OBJNR после INOB→V_EQUI', timestamp)
            return (0, 0)
        work['equipment_status_code'] = objnr_s.map(
            lambda k: status_lookup.get(norm_objnr(k)) or status_lookup.get(self._norm_equipment_join_key(k), '')
        )
        ag_col = self._find_account_group_column(work)
        if not ag_col:
            self._log_skipped_rule(rule, table_name, f'{rule_code}: не найден account_group_code (KNA1 via V_EQUI.KUNDE)', timestamp)
            return (0, 0)
        if 'equipment_model' not in work.columns or 'cde_type' not in work.columns:
            self._log_skipped_rule(rule, table_name, f'{rule_code}: не удалось присоединить V_EQUI model/cde_type', timestamp)
            return (0, 0)

        print(f'      [DEBUG] {rule_code}: dm path INOB+V_EQUI+JEST+TJ30T; matrix={matrix_path}; rows={len(work):,}')

        results = []
        skip_reasons = []
        for idx in work.index:
            why = cooler_scope_skip_reason(
                model=work.at[idx, 'equipment_model'],
                cde_type=work.at[idx, 'cde_type'],
                status=work.at[idx, 'equipment_status_code'],
                account_group=work.at[idx, ag_col],
                require_model=True,
                doors=work.at[idx, doors_col],
                category=work.at[idx, cat_col],
                require_doors=True,
                require_category=True,
            )
            if why:
                skip_reasons.append(why)
                results.append(None)
                continue
            matnr_raw = ''
            if '_matnr' in work.columns:
                matnr_raw = work.at[idx, '_matnr']
            elif 'MATNR' in work.columns:
                matnr_raw = work.at[idx, 'MATNR']
            matnr_key = norm_material_key(matnr_raw)
            cat_key = norm_category_code(work.at[idx, cat_col])
            if matnr_key and matnr_key in skip_materials:
                skip_reasons.append(f'material {matnr_key} excluded from RCCONF_278.1')
                results.append(None)
                continue
            if cat_key and cat_key in skip_categories:
                skip_reasons.append(f'category {cat_key} excluded from RCCONF_278.1')
                results.append(None)
                continue
            results.append(eval_rcconf_278_1(work.at[idx, cat_col], work.at[idx, doors_col], matrix))

        result_s = pd.Series(results, index=work.index, dtype=object)
        evaluated_mask = result_s.notna()
        total_rows = int(evaluated_mask.sum())
        if total_rows == 0:
            extras = (
                f'pivot rows={len(work):,}, INOB→V_EQUI model filled='
                f'{int(sum(1 for v in work["equipment_model"].tolist() if str(v or "").strip() not in ("", "nan", "None", "NaN", "<NA>"))):,}.'
            )
            msg = self._summarize_cooler_scope_skips(skip_reasons, n_input=len(work), rule_code=rule_code, extras=extras)
            print(f'      [SKIP] {msg}')
            self._log_skipped_rule(rule, table_name, msg, timestamp)
            return (0, 0)
        error_mask = evaluated_mask & (result_s == '0')
        error_count = int(error_mask.sum())

        validator = self._get_validator_for_rule(
            rule.get('rule_description', ''),
            rule.get('quality_category', 'Conformity'),
            {
                'rule_code': rule_code,
                'rule_description': rule.get('rule_description', ''),
                'quality_category': rule.get('quality_category', 'Conformity'),
                'table_name': table_name,
                'matched_column': doors_col,
                'original_column': rule.get('column_name_checked', 'ATINN_52'),
            },
        )
        err_desc = (
            'Door equivalent (to_decimal(number_of_doors,1,1)) does not match any '
            'conf_cde_category_door_equivalent value for cde_category_code.'
        )
        error_df = validator._prepare_error_dataframe(work, error_mask, 'CONFORMITY', err_desc) if error_count > 0 else None
        if error_df is not None and not error_df.empty:
            error_df['LOOKUP_CDE_CATEGORY'] = work.loc[error_df.index, cat_col].map(norm_category_code).values
            error_df['LOOKUP_NUMBER_OF_DOORS'] = [to_decimal_doors(v) for v in work.loc[error_df.index, doors_col].tolist()]
            error_df['LOOKUP_ALLOWED_DOOR_EQ'] = error_df['LOOKUP_CDE_CATEGORY'].map(
                lambda c: ', '.join(str(x) for x in sorted(matrix.get(c) or set()))
            ).values
            error_df['LOOKUP_EQUIPMENT_STATUS'] = work.loc[error_df.index, 'equipment_status_code'].map(norm_equipment_status).values
            error_df['LOOKUP_ACCOUNT_GROUP'] = work.loc[error_df.index, ag_col].map(norm_block_code).values
            error_df['DQ_RULE_CHECK_COLUMNS'] = (
                f'dm_customer_equipment: AUSP ATINN_30/52 via INOB.CUOBJ vs '
                f'{os.path.basename(matrix_path or "conf_cde_category_door_equivalent.json")}'
            )

        is_suspicious = self._check_if_suspicious(rule_code, error_count, total_rows)
        if save_result:
            rule_info = {
                'rule_code': rule_code,
                'rule_description': rule.get('rule_description', 'Unknown rule'),
                'quality_category': rule.get('quality_category', 'Unknown'),
                'table_name': table_name,
                'original_column': rule.get('column_name_checked', 'ATINN_52'),
                'matched_column': doors_col,
            }
            if self._parallel_lock:
                with self._parallel_lock:
                    self._save_rule_result(rule_info, total_rows, error_count, 0, timestamp, is_suspicious)
                    if error_df is not None and not error_df.empty:
                        self._save_rule_error_with_limit(rule_code, table_name, error_df, error_count, is_suspicious, total_rows=total_rows)
            else:
                self._save_rule_result(rule_info, total_rows, error_count, 0, timestamp, is_suspicious)
                if error_df is not None and not error_df.empty:
                    self._save_rule_error_with_limit(rule_code, table_name, error_df, error_count, is_suspicious, total_rows=total_rows)
        elif error_df is not None and not error_df.empty:
            self._save_rule_error_with_limit(rule_code, table_name, error_df, error_count, is_suspicious, total_rows=total_rows)
        print(f'      [RESULT] {rule_code}: evaluated={total_rows:,}, errors={error_count:,}')
        return (error_count, total_rows)

    def _table_rules_need_kna1_enrich(self, table_name, table_rules) -> bool:
        tn = str(table_name or '').strip().upper()
        if tn in self.KNA1_JOIN_VIA_BUT020_TABLES or self._is_lot_gc_adr_table(table_name):
            return True
        if self._is_ausp_customer_table(table_name):
            return True
        for rule in table_rules or []:
            if self._rule_uses_dm_customer_general(rule):
                return True
            rc = str(rule.get('rule_code') or '').strip().upper()
            if rc in self.RULES_FORCE_KNA1_KTOKD_JOIN or rc in self.RULES_LOT_GC_ADR_BUT020:
                return True
            td = str(rule.get('technical_definition') or rule.get('technical_definition_RU') or '').lower()
            if 'account_group' in td or 'ktokd' in td or 'order_block' in td or 'aufsd' in td:
                return True
        return False

    def _is_ausp_customer_table(self, table_name) -> bool:
        """Customer AUSP / AUSP_* (143/601/148/151). Not AUSP_EQUIPMENT."""
        tn = str(table_name or '').strip().upper()
        if tn == self.AUSP_EQUIPMENT_TABLE:
            return False
        if tn in self.AUSP_KNA1_VIA_BUT000_TABLES or tn in getattr(self, 'AUSP_TABLE_GROUP', ()):
            return True
        return tn.startswith('AUSP_') and tn != self.AUSP_EQUIPMENT_TABLE

    def _preenrich_table_for_kna1_joins(self, df, table_name, table_rules):
        """Один раз на таблицу: PARTNER (BUT020/BUT000) + KTOKD + AUFSD — дальше правила только фильтруют."""
        if df is None or df.empty:
            return df
        if not self._table_rules_need_kna1_enrich(table_name, table_rules):
            return df
        cache_key = str(table_name or '').strip().upper()
        if cache_key in getattr(self, '_table_kna1_preenrich_done', set()):
            # Уже обогащали в этом прогоне; attrs могут быть на df
            if self._find_account_group_column(df) and self._find_order_block_column(df):
                print(f'   [CACHE] {table_name}: KNA1/BUT attrs уже на df — skip pre-enrich')
                return df
        t0 = time.time()
        n_rules = len(table_rules or [])
        print(f'   [CACHE] Pre-enrich {table_name}: BUT020/BUT000/KNA1 attrs once for {n_rules} rule(s)...')
        out = self._attach_kna1_scope_attrs(df, table_name, rule_code=f'PREENRICH:{cache_key}')
        if not hasattr(self, '_table_kna1_preenrich_done') or self._table_kna1_preenrich_done is None:
            self._table_kna1_preenrich_done = set()
        self._table_kna1_preenrich_done.add(cache_key)
        ag = self._find_account_group_column(out)
        ob = self._find_order_block_column(out)
        partner = next((c for c in out.columns if str(c).strip().upper() == 'PARTNER'), None)
        print(
            f'   [CACHE] Pre-enrich {table_name} done in {time.time() - t0:.1f}s '
            f'(PARTNER={"yes" if partner else "no"}, KTOKD={"yes" if ag else "no"}, AUFSD={"yes" if ob else "no"})'
        )
        return out

    def _attach_kna1_scope_attrs(self, df, table_name, rule_code='PREENRICH'):
        """Attach PARTNER (via BUT020/BUT000 if needed) + account_group_code + order_block_code."""
        if df is None or df.empty:
            return df
        out = df
        tn = str(table_name or '').strip().upper()
        need_but020 = tn in self.KNA1_JOIN_VIA_BUT020_TABLES or self._is_lot_gc_adr_table(table_name)
        need_but000 = self._is_ausp_customer_table(table_name)
        partner_col = next((c for c in out.columns if str(c).strip().upper() == 'PARTNER'), None)
        partner_filled = self._non_empty_key_count(out[partner_col]) if partner_col else 0
        if need_but020 and partner_filled == 0:
            if self._is_lot_gc_adr_table(table_name):
                out, _jc = self._merge_lot_gc_adr_partner_from_but020(out, table_name, rule_code)
            else:
                out, _jc = self._merge_adrc_partner_from_but020(out, table_name, rule_code)
            partner_col = next((c for c in out.columns if str(c).strip().upper() == 'PARTNER'), None)
            partner_filled = self._non_empty_key_count(out[partner_col]) if partner_col else 0
        if need_but000 and partner_filled == 0:
            out, _jc = self._merge_ausp_partner_from_but000(out, table_name, rule_code)
        if not self._find_account_group_column(out):
            out = self._ensure_account_group_for_dm_customer_general(out, table_name, rule_code)
        if not self._find_order_block_column(out):
            out = self._ensure_aufsd_for_dm_customer_general(out, table_name, rule_code)
        return out

    def _ensure_account_group_for_dm_customer_general(self, df, table_name, rule_code):
        """Подтянуть KTOKD/account_group_code из KNA1 (BUT020 для ADR*; BUT000 для AUSP)."""
        if df is None or df.empty:
            return df
        if self._find_account_group_column(df):
            return df
        tn = str(table_name or '').strip().upper()
        try:
            if self._is_ausp_customer_table(table_name):
                return self._join_kna1_ktokd_ausp_via_but000(df, table_name, rule_code)
            if self._is_lot_gc_adr_table(table_name):
                return self._join_kna1_ktokd_lot_gc_adr_via_but020(df, table_name, rule_code)
            if tn in self.KNA1_JOIN_VIA_BUT020_TABLES or (self._is_adrc_table(table_name) and not self._is_lot_gc_adr_table(table_name)):
                # ADRC/ADR2/ADR6: PARTNER через BUT020, затем KTOKD
                out, join_col = self._merge_adrc_partner_from_but020(df, table_name, rule_code)
                if join_col and join_col in out.columns and self._non_empty_key_count(out[join_col]) > 0:
                    return self._merge_kna1_account_group_from_lookup(out, table_name, rule_code, join_col)
                return self._add_account_group_code_from_kna1(out if out is not None else df, table_name, rule_code)
            return self._add_account_group_code_from_kna1(df, table_name, rule_code)
        except Exception as e:
            print(f'      [WARN] {rule_code}: не удалось добавить KTOKD для dm_customer_general: {e}')
            return df

    def _ensure_aufsd_for_dm_customer_general(self, df, table_name, rule_code):
        """Подтянуть AUFSD / order_block_code из KNA1, если ещё нет."""
        if df is None or df.empty:
            return df
        if self._find_order_block_column(df):
            return df
        out = df
        join_col = None
        # после BUT020/BUT000/KTOKD join обычно есть PARTNER
        for name in ('PARTNER', 'KUNNR', 'CUSTOMER', 'Customer'):
            hit = next((c for c in out.columns if str(c).strip().upper() == name.upper()), None)
            if hit and self._non_empty_key_count(out[hit]) > 0:
                join_col = hit
                break
        if not join_col and self._is_ausp_customer_table(table_name):
            out, join_col = self._merge_ausp_partner_from_but000(out, table_name, rule_code)
        if not join_col:
            join_col = self._pick_best_kunnr_column(out, table_name)
        if not join_col:
            print(f'      [WARN] {rule_code}: нет ключа клиента для JOIN KNA1.AUFSD (dm_customer_general)')
            return out
        return self._add_order_block_code_from_kna1_customer(out, table_name, rule_code, join_col)

    def _filter_rows_exclude_aufsd_blocked_dm_general(self, df, rule_code):
        """dm_customer_general: исключить AUFSD=S (и др. из DM_CUSTOMER_GENERAL_AUFSD_EXCLUDE)."""
        if df is None or df.empty:
            return df
        ob_col = self._find_order_block_column(df)
        if not ob_col:
            print(f'      [WARN] {rule_code}: AUFSD/order_block не найден — фильтр «без блока S» не применён')
            return df
        ob = df[ob_col].astype(str).str.strip().str.upper()
        blocked = ob.isin(self.DM_CUSTOMER_GENERAL_AUFSD_EXCLUDE)
        n_blocked = int(blocked.sum())
        out = df.loc[~blocked].copy()
        print(
            f'      [FILTER] {rule_code}: dm_customer_general -> AUFSD not in '
            f'{sorted(self.DM_CUSTOMER_GENERAL_AUFSD_EXCLUDE)}: осталось {len(out):,}/{len(df):,} '
            f'(исключено block S: {n_blocked:,})'
        )
        return out

    def _scope_df_to_ktokd_9038_for_dm_customer_general(self, df, table_name, rule_code, rule, timestamp):
        """
        Жёсткий scope dm_customer_general:
          - KTOKD=9038
          - AUFSD не содержит блок S
        Returns filtered df, or None if rule should be skipped (no rows).
        """
        if df is None:
            return None
        out = self._ensure_account_group_for_dm_customer_general(df, table_name, rule_code)
        before_ktokd = len(out) if out is not None else 0
        out = self._filter_rows_only_ktokd_9038(out, rule_code)
        skipped_ktokd = before_ktokd - (len(out) if out is not None else 0)
        print(f"      [FILTER] {rule_code}: dm_customer_general -> hard KTOKD=9038: {len(out) if out is not None else 0:,} из {before_ktokd:,} (skip не 9038: {skipped_ktokd:,})")
        if out is None or out.empty:
            self._log_skipped_rule(
                rule, table_name,
                f'{rule_code}: dm_customer_general — нет строк с KTOKD=9038 после JOIN/фильтра',
                timestamp,
            )
            return None
        out = self._ensure_aufsd_for_dm_customer_general(out, table_name, rule_code)
        before_aufsd = len(out)
        out = self._filter_rows_exclude_aufsd_blocked_dm_general(out, rule_code)
        if out is None or out.empty:
            self._log_skipped_rule(
                rule, table_name,
                f'{rule_code}: dm_customer_general — нет строк после исключения AUFSD=S (было {before_aufsd:,} с KTOKD=9038)',
                timestamp,
            )
            return None
        out = self._attach_kna1_ktokd_export_columns(out, rule_code)
        return out

    def _filter_rows_only_ktokd_9038(self, df, rule_code):
        from utils.sap_account_keys import norm_sap_account_group
        if df is None or df.empty:
            return df
        ag_col = self._find_account_group_column(df)
        if not ag_col:
            print(f'      [WARN] {rule_code}: account_group_code/KTOKD не найден — scope «только 9038» невозможен')
            return df.iloc[0:0].copy()
        ag_norm = df[ag_col].apply(norm_sap_account_group)
        mask = ag_norm == '9038'
        matched = int(mask.sum())
        filled_ktokd = int((ag_norm != '').sum())
        self._last_kna1_join_stats = {'rows_after_join': len(df), 'filled_ktokd': filled_ktokd, 'n9038': matched}
        print(f'      [FILTER] {rule_code}: KTOKD=9038 (KNA1) -> {matched:,} из {len(df):,} (с заполненным KTOKD: {filled_ktokd:,})')
        if matched == 0 and len(df) > 0:
            top = ag_norm[ag_norm != ''].value_counts().head(8)
            if not top.empty:
                print(f'      [FILTER] топ KTOKD после JOIN KNA1: {top.to_dict()}')
            else:
                print(f'      [WARN] {rule_code}: после JOIN KNA1 колонка {ag_col} пуста у всех {len(df):,} строк — проверьте ключ Customer/KUNNR')
        return df[mask].copy()

    def _resolve_kna1_kunnr_column(self, df):
        if df is None or df.empty:
            return None
        try:
            from utils.column_map_resolver import resolve_column_in_df
            col = resolve_column_in_df(df, 'KUNNR', 'KNA1', self.column_map, parent_dir)
            if col:
                return col
        except ImportError:
            pass
        return self._find_kunnr_column(df) or next((c for c in df.columns if str(c).strip().upper() in ('KUNNR', 'CUSTOMER', 'KUNN')), None)

    def _find_partner_column(self, df, table_name=None):
        if df is None or df.empty or (not hasattr(df, 'columns')):
            return None
        cols = list(df.columns)
        if table_name and getattr(self, 'column_map', None) and (table_name in self.column_map):
            for key in ('partner', 'partner_column', 'PARTNER', 'partners'):
                if key in self.column_map[table_name]:
                    phys = self.column_map[table_name][key]
                    if phys and str(phys).strip() in cols:
                        return str(phys).strip()
                    for c in cols:
                        if str(c).strip().upper() == str(phys).strip().upper():
                            return c
        if table_name and table_name in getattr(self, 'TABLE_UNIQUE_PARTNER', ()):
            config_col = self._load_partner_column_config(table_name)
            if config_col:
                config_upper = config_col.strip().upper()
                for c in cols:
                    if str(c).strip().upper() == config_upper:
                        return c
                if config_col in cols:
                    return config_col
        col_upper = {str(c).strip().upper(): c for c in cols}
        tn = str(table_name or '').strip().upper()
        if tn == 'KNVP':
            try:
                from utils.column_map_resolver import resolve_column_in_df
                for sap in ('KUNNR', 'Customer'):
                    col = resolve_column_in_df(df, sap, table_name, self.column_map, parent_dir)
                    if col:
                        return col
            except ImportError:
                pass
            for name in ('KUNNR', 'CUSTOMER', 'CUSTOMER_1'):
                if name in col_upper:
                    return col_upper[name]
        if tn == 'BUT0BK':
            for name in ('PARTNER', 'BUSINESS_PARTNER', 'BUSINESS PARTNER'):
                if name in col_upper:
                    return col_upper[name]
        for name in ('PARTNER', 'PARTNERS', 'PARTNER_ID', 'PARTNER_NUM', 'BP', 'CUSTOMER', 'KUNNR', 'PARTNER_CODE', 'CUSTOMER_ID', 'BP_NUMBER'):
            if name in col_upper:
                return col_upper[name]
        skip_client = tn in self.KNA1_JOIN_VIA_BUT020_TABLES
        if tn != 'BUT0BK' and (not skip_client):
            for name in ('CLIENT',):
                if name in col_upper:
                    return col_upper[name]
        for cu, col in col_upper.items():
            if skip_client and self._is_blocked_kna1_join_column(col):
                continue
            if 'PARTNER' in cu or cu.startswith('PARTNER') or ('CLIENT' in cu and not skip_client) or ('KUNNR' in cu) or (cu == 'BP'):
                return col
        for col in cols:
            cu = str(col).upper()
            if skip_client and self._is_blocked_kna1_join_column(col):
                continue
            if 'PARTNER' in cu or 'CUSTOMER' in cu or 'KUNNR' in cu or ('BP' in cu) or ('CUST' in cu) or ('CLIENT' in cu and not skip_client):
                return col
        if table_name and table_name in getattr(self, 'TABLE_UNIQUE_PARTNER', ()) and (len(cols) > 0):
            try:
                best_col = None
                best_nunique = 0
                for c in cols:
                    n = df[c].nunique()
                    if n > best_nunique and n <= len(df) and (n > 1):
                        best_nunique = n
                        best_col = c
                if best_col:
                    return best_col
            except Exception:
                pass
        return None

    def _scope_but0bk_to_kna1_partners(self, df, table_name, rule_code):
        try:
            if df is None or df.empty:
                return df
            partner_col = self._resolve_but0bk_partner_column(df, table_name=table_name)
            if not partner_col:
                print(f'      [WARN] {rule_code}: в {table_name} не найдена колонка партнёра (PARTNER/Business_Partner)')
                return df.iloc[0:0].copy()
            try:
                kna1_df = self._get_table_for_rules('KNA1')
            except Exception:
                kna1_df = None
            if kna1_df is None or kna1_df.empty:
                try:
                    if hasattr(self.memory_manager, 'load_selected_tables_to_ram'):
                        self.memory_manager.load_selected_tables_to_ram(['KNA1'], add_reference_tables=False)
                    kna1_df = self._get_table_for_rules('KNA1')
                except Exception:
                    kna1_df = None
            if kna1_df is None or kna1_df.empty:
                try:
                    conn = connect_sqlite(self.db_path)
                    try:
                        kna1_df = pd.read_sql_query('SELECT "Customer" AS "KUNNR" FROM "KNA1"', conn)
                    except Exception:
                        try:
                            kna1_df = pd.read_sql_query('SELECT "KUNNR" FROM "KNA1"', conn)
                        except Exception:
                            kna1_df = pd.read_sql_query('SELECT * FROM "KNA1"', conn)
                    conn.close()
                    kna1_df = self._apply_rule_time_column_map(kna1_df, 'KNA1')
                except Exception as e:
                    print(f'      [WARN] {rule_code}: не удалось загрузить KNA1 для scope: {e}')
                    return df.iloc[0:0].copy()
            if kna1_df is None or kna1_df.empty:
                print(f'      [WARN] {rule_code}: KNA1 пуста, scope невозможен')
                return df.iloc[0:0].copy()
            kna1_kunnr_col = self._resolve_kna1_kunnr_column(kna1_df)
            if not kna1_kunnr_col:
                print(f'      [WARN] {rule_code}: в KNA1 не найдена колонка KUNNR/Customer для scope')
                return df.iloc[0:0].copy()
            left = df[partner_col].apply(self._norm_customer_partner_key)
            right = kna1_df[kna1_kunnr_col].apply(self._norm_customer_partner_key)
            kna1_keys = set(right[right != ''].unique().tolist())
            if not kna1_keys:
                return df.iloc[0:0].copy()
            mask = left.isin(kna1_keys)
            matched = int(mask.sum())
            print(f'      [JOIN] {rule_code}: {table_name}.{partner_col} -> KNA1.{kna1_kunnr_col}, совпало строк: {matched:,}')
            return df[mask].copy()
        except Exception as e:
            print(f'      [WARN] {rule_code}: ошибка scope BUT0BK по KNA1 партнёрам: {e}')
            return df.iloc[0:0].copy()

    def _get_reference_table_for_rule(self, rule_code, config_key):
        root = os.path.dirname(os.path.dirname(os.path.abspath(__file__))) if __file__ else os.getcwd()
        for path in [os.path.join(root, 'json files', 'conf_sales_group_office.json'), os.path.join(os.getcwd(), 'json files', 'conf_sales_group_office.json'), os.path.join(root, 'config', 'conf_sales_group_office.json')]:
            path = os.path.abspath(path)
            if os.path.isfile(path):
                try:
                    with open(path, 'r', encoding='utf-8') as f:
                        cfg = json.load(f)
                    name = cfg.get(config_key) or cfg.get('reference_table')
                    if name and isinstance(name, str) and name.strip():
                        return name.strip()
                except Exception:
                    pass
        return None

    def _load_allowed_vkgrp_vkbur_from_json(self):
        root = os.path.dirname(os.path.dirname(os.path.abspath(__file__))) if __file__ else os.getcwd()
        for path in [os.path.join(root, 'json files', 'conf_sales_group_office.json'), os.path.join(os.getcwd(), 'json files', 'conf_sales_group_office.json'), os.path.join(root, 'config', 'conf_sales_group_office.json')]:
            path = os.path.abspath(path)
            if os.path.isfile(path):
                try:
                    with open(path, 'r', encoding='utf-8') as f:
                        cfg = json.load(f)
                    arr = cfg.get('allowed_combinations') or cfg.get('combinations')
                    if not arr or not isinstance(arr, list):
                        return None
                    result = set()
                    for item in arr:
                        if isinstance(item, dict):
                            vg = item.get('VKGRP') or item.get('vkgrp') or item.get('sales_group_code') or item.get('sales_group')
                            vb = item.get('VKBUR') or item.get('vkbur') or item.get('sales_office_code') or item.get('sales_office')
                            if vg is not None and vb is not None:
                                result.add((str(vg).strip(), str(vb).strip()))
                        elif isinstance(item, (list, tuple)) and len(item) >= 2:
                            result.add((str(item[0]).strip(), str(item[1]).strip()))
                    return result if result else None
                except Exception:
                    pass
        return None

    def _resolve_vkgrp_vkbur_columns(self, df, table_name):
        if df is None or getattr(df, 'empty', True):
            return (None, None)
        for tbl in (table_name, 'KNVV', 'TVBVK'):
            vkgrp_col = self._resolve_column_for_rule(df, 'VKGRP', tbl)
            vkbur_col = self._resolve_column_for_rule(df, 'VKBUR', tbl)
            if vkgrp_col and vkbur_col and vkgrp_col in df.columns and vkbur_col in df.columns:
                return (vkgrp_col, vkbur_col)
        cols = {str(c).strip(): c for c in df.columns}
        vkgrp_col = cols.get('SGrp') or cols.get('VKGRP')
        vkbur_col = cols.get('SOff_') or cols.get('VKBUR')
        return (vkgrp_col, vkbur_col)

    def _load_allowed_vkgrp_vkbur_pairs(self, ref_table_name, norm_fn):
        ref_table_name = (ref_table_name or 'TVBVK').strip()
        ref_df = self.memory_manager.get_table(ref_table_name)
        if (ref_df is None or ref_df.empty) and getattr(self, 'db_path', None):
            try:
                self.memory_manager.load_selected_tables_to_ram([ref_table_name], add_reference_tables=False)
                ref_df = self.memory_manager.get_table(ref_table_name)
            except Exception:
                ref_df = self.memory_manager.get_table(ref_table_name)
        if ref_df is not None and not ref_df.empty:
            ref_filtered = ref_df.copy()
            spras_col = next((c for c in ref_filtered.columns if str(c).strip().upper() == 'SPRAS'), None)
            if spras_col:
                ref_filtered = ref_filtered[ref_filtered[spras_col].astype(str).str.strip().str.upper() == 'E'].copy()
                if self.debug:
                    print(f"      [REF] {ref_table_name}: фильтр SPRAS='E' -> {len(ref_filtered):,} строк")
            vkgrp_col, vkbur_col = self._resolve_vkgrp_vkbur_columns(ref_filtered, ref_table_name)
            if vkgrp_col and vkbur_col:
                allowed_pairs = set()
                for _, row in ref_filtered[[vkgrp_col, vkbur_col]].dropna().iterrows():
                    vg = norm_fn(row[vkgrp_col])
                    vb = norm_fn(row[vkbur_col])
                    if vg and vb:
                        allowed_pairs.add((vg, vb))
                if allowed_pairs:
                    return (allowed_pairs, ref_table_name)
        json_pairs = self._load_allowed_vkgrp_vkbur_from_json()
        if json_pairs:
            normalized = set()
            for a, b in json_pairs:
                vg = norm_fn(a)
                vb = norm_fn(b)
                if vg and vb:
                    normalized.add((vg, vb))
            if normalized:
                return (normalized, 'conf_sales_group_office.json')
        return (None, None)

    def _load_vkorg_cluster_scope_from_json(self):
        root = os.path.dirname(os.path.dirname(os.path.abspath(__file__))) if __file__ else os.getcwd()
        for path in [os.path.join(root, 'json files', 'conf_sales_group_office.json'), os.path.join(os.getcwd(), 'json files', 'conf_sales_group_office.json'), os.path.join(root, 'config', 'conf_sales_group_office.json')]:
            path = os.path.abspath(path)
            if os.path.isfile(path):
                try:
                    with open(path, 'r', encoding='utf-8') as f:
                        cfg = json.load(f)
                    arr = cfg.get('vkorg_cluster_scope') or cfg.get('allowed_vkorg_cluster') or cfg.get('vkorg_cluster_combinations')
                    if not arr or not isinstance(arr, list):
                        return None
                    out = set()
                    for item in arr:
                        if not isinstance(item, dict):
                            continue
                        vg = item.get('VKORG') or item.get('vkorg') or item.get('sales_org')
                        cl = item.get('CLUSTER') or item.get('cluster') or item.get('KVGR4') or item.get('customer_group_4_code')
                        vg = self._norm_lookup_value(vg).upper() if vg is not None else ''
                        cl = self._norm_lookup_value(cl).upper() if cl is not None else ''
                        if vg and cl:
                            out.add((vg, cl))
                    return out if out else None
                except Exception:
                    pass
        return None

    def _norm_lookup_value(self, value):
        if value is None or (isinstance(value, float) and pd.isna(value)):
            return ''
        s = str(value).replace('\xa0', ' ').replace('\ufeff', '').strip().strip("'").strip('"').strip()
        if s.lower() in {'', 'none', 'null', 'nan', '<na>', 'nat', '-', '.', 'n/a', 'na'}:
            return ''
        if s.endswith('.0'):
            s = re.sub('\\.0+$', '', s)
        return s

    def _load_planning_group_matrix(self):
        root = os.path.dirname(os.path.dirname(os.path.abspath(__file__))) if __file__ else os.getcwd()
        for path in [os.path.join(root, 'json files', 'conf_planning_group_matrix.json'), os.path.join(os.getcwd(), 'json files', 'conf_planning_group_matrix.json'), os.path.join(root, 'config', 'conf_planning_group_matrix.json')]:
            path = os.path.abspath(path)
            if os.path.isfile(path):
                try:
                    with open(path, 'r', encoding='utf-8') as f:
                        cfg = json.load(f)
                    rules = cfg.get('rules') if isinstance(cfg, dict) else None
                    if isinstance(rules, list) and rules:
                        return (rules, path)
                except Exception:
                    pass
        return (None, None)

    def _add_customer_group_4_from_knvv(self, df, table_name, rule_code):
        if df is None or df.empty:
            return df
        try:
            existing = next((c for c in df.columns if str(c).strip().lower() in ('customer_group_4_code', 'kvgr4')), None)
            if existing:
                return df
            kunnr_col = self._find_kunnr_column(df) or next((c for c in df.columns if str(c).strip().upper() == 'KUNNR'), None)
            if not kunnr_col:
                print(f'      [WARN] Колонка KUNNR не найдена в {table_name} для правила {rule_code}')
                return df
            knvv_df = self.memory_manager.get_table('KNVV')
            if (knvv_df is None or knvv_df.empty) and getattr(self, 'db_path', None):
                try:
                    self.memory_manager.load_selected_tables_to_ram(['KNVV'], add_reference_tables=False)
                    knvv_df = self.memory_manager.get_table('KNVV')
                except Exception:
                    knvv_df = self.memory_manager.get_table('KNVV')
            if knvv_df is None or knvv_df.empty:
                print(f'      [WARN] Таблица KNVV не найдена или пуста для правила {rule_code}')
                return df
            knvv_kunnr_col = next((c for c in knvv_df.columns if str(c).strip().upper() == 'KUNNR'), None) or self._find_kunnr_column(knvv_df)
            kvgr4_col = next((c for c in knvv_df.columns if str(c).strip().upper() in ('KVGR4', 'CUSTOMER_GROUP_4_CODE')), None) or self._find_column_alternative(knvv_df.columns, 'KVGR4', 'KNVV')
            if not knvv_kunnr_col or not kvgr4_col:
                print(f'      [WARN] В KNVV не найдены KUNNR/KVGR4 для правила {rule_code}')
                return df

            def _norm_kunnr(series):
                s = series.astype(str).str.strip()
                s = s.str.replace('\\.0$', '', regex=True)
                s = s.str.replace('\\D+', '', regex=True)
                return s.str.zfill(10)
            knvv_join = knvv_df[[knvv_kunnr_col, kvgr4_col]].copy()
            kvgr4_norm = knvv_join[kvgr4_col].apply(self._norm_lookup_value)
            knvv_join = knvv_join[kvgr4_norm != ''].copy()
            if knvv_join.empty:
                print(f'      [WARN] В KNVV нет заполненных KVGR4 для правила {rule_code}')
                return df
            knvv_join['_kunnr_key'] = _norm_kunnr(knvv_join[knvv_kunnr_col])
            knvv_join['customer_group_4_code'] = knvv_join[kvgr4_col].apply(self._norm_lookup_value)
            knvv_join = knvv_join.drop_duplicates(subset=['_kunnr_key'], keep='first')
            df_joined = df.copy()
            df_joined['_kunnr_key'] = _norm_kunnr(df_joined[kunnr_col])
            df_joined = df_joined.merge(knvv_join[['_kunnr_key', 'customer_group_4_code']], on='_kunnr_key', how='left').drop(columns=['_kunnr_key'], errors='ignore')
            filled = int(df_joined['customer_group_4_code'].apply(lambda v: self._norm_lookup_value(v) != '').sum())
            print(f'      [JOIN] Добавлен customer_group_4_code из KNVV (KVGR4) для правила {rule_code}. Строк: {len(df_joined)} (было {len(df)}), заполнено customer_group_4_code: {filled} ({filled / max(len(df_joined), 1) * 100:.1f}%)')
            return df_joined
        except Exception as e:
            print(f'      [WARN] Ошибка добавления customer_group_4_code из KNVV для {rule_code}: {e}')
            return df

    def _load_partner_column_config(self, table_name):
        if table_name not in getattr(self, 'TABLE_UNIQUE_PARTNER', ()):
            return None
        root = os.path.dirname(os.path.dirname(os.path.abspath(__file__))) if __file__ else os.getcwd()
        for path in [os.path.join(root, 'json files', 'conf_zbut0000p_partner.json'), os.path.join(os.getcwd(), 'json files', 'conf_zbut0000p_partner.json'), os.path.join(root, 'config', 'conf_zbut0000p_partner.json')]:
            path = os.path.abspath(path)
            if os.path.isfile(path):
                try:
                    with open(path, 'r', encoding='utf-8') as f:
                        cfg = json.load(f)
                    col = cfg.get('partner_column') or cfg.get('partner_column_name')
                    if col and isinstance(col, str) and col.strip():
                        return col.strip()
                except Exception:
                    pass
        return None

    def _apply_unique_partner_counts_if_needed(self, table_name, df, error_df, total_rows, error_count):
        tbl = str(table_name or '').strip().upper()
        if tbl not in self.TABLE_UNIQUE_PARTNER and tbl != 'ADR2':
            return (total_rows, error_count)
        partner_col = self._find_partner_column(df, table_name=table_name)
        if not partner_col and tbl == 'ADR2':
            df_with_partner = self._ensure_adr2_has_partner(df, '')
            partner_col = self._find_partner_column(df_with_partner, table_name='ADR2')
        if not partner_col:
            if not hasattr(self, '_partner_warned_tables'):
                self._partner_warned_tables = set()
            if table_name not in self._partner_warned_tables:
                self._partner_warned_tables.add(table_name)
                print(f'      [WARN] [{table_name}] Колонка PARTNER не найдена — подсчёт без удаления дублей (будут миллионы строк). Укажите имя колонки в conf_zbut0000p_partner.json (partner_column). Колонки: {list(df.columns)[:30]}')
            return (total_rows, error_count)
        total_rows = int(df[partner_col].nunique())
        if error_df is None or error_df.empty:
            error_count = 0
        elif partner_col in error_df.columns:
            error_count = int(error_df[partner_col].nunique())
        else:
            try:
                common = error_df.index.intersection(df.index)
                if len(common) >= len(error_df) * 0.99:
                    error_count = int(df.loc[error_df.index, partner_col].nunique())
                else:
                    error_count = int(error_count)
            except Exception:
                error_count = int(error_count)
        print(f'      [{table_name}] Подсчёт по уникальным {partner_col} (дубли исключены): всего {total_rows:,} клиентов, с ошибками: {error_count:,}')
        return (total_rows, error_count)

    def _find_column_alternative(self, columns, column_name, table_name):
        try:
            from utils.column_map_resolver import resolve_column, map_logical_to_sap
            sap = map_logical_to_sap(table_name, column_name, self.column_map, parent_dir)
            for target in (sap, column_name):
                found = resolve_column(columns, target, table_name, self.column_map, parent_dir)
                if found:
                    return found
        except ImportError:
            pass
        return None

    def _find_most_similar_column(self, columns, target_column):
        target_upper = target_column.upper().replace('_', '')
        best_match = None
        best_score = 0
        for col in columns:
            col_upper = col.upper().replace('_', '')
            if len(col_upper) < 4:
                continue
            score = 0
            if col_upper == target_upper:
                score += 100
            if len(target_upper) >= 4 and (target_upper in col_upper or col_upper in target_upper):
                score += 50
            common = set(target_upper) & set(col_upper)
            if len(common) > 0:
                score += len(common) * 2
            if score > best_score:
                best_score = score
                best_match = col
        return best_match if best_score > 10 else None

    def _extract_second_column_from_description(self, rule_code, rule_description, columns, first_column, table_name=None):
        desc_lower = rule_description.lower()
        patterns = {'name 1': ['name_org1', 'name1', 'name_1', 'organization_1_name'], 'name 2': ['name_org2', 'name2', 'name_2', 'organization_2_name'], 'name 3': ['name_org3', 'name3', 'name_3', 'organization_3_name'], 'name 4': ['name_org4', 'name4', 'name_4', 'organization_4_name'], 'tax 1': ['taxnum1', 'taxnum', 'tax_1_value'], 'tax 2': ['taxnum2', 'taxnum', 'tax_2_value'], 'tax 3': ['taxnum3', 'taxnum', 'tax_3_value'], 'tax 4': ['taxnum4', 'taxnum', 'tax_4_value'], 'tax 5': ['taxnum5', 'taxnum', 'tax_5_value'], 'tax 6': ['taxnum6', 'taxnum', 'tax_6_value']}
        second_column_candidate = None
        for key, variations in patterns.items():
            for variation in variations:
                if variation in desc_lower:
                    if variation not in first_column.lower():
                        second_column_candidate = variation
                        break
            if second_column_candidate:
                break
        if not second_column_candidate:
            if 'Tax Number 1 и Tax Number 2' in rule_description:
                if 'TAXNUM' in first_column.upper():
                    second_column_candidate = 'TAXNUM1' if 'TAXNUM2' in first_column.upper() else 'TAXNUM2'
            elif 'Name 3 и Name 4' in rule_description:
                if 'NAME' in first_column.upper():
                    second_column_candidate = 'NAME4' if 'NAME3' in first_column.upper() else 'NAME3'
            elif 'Street и House Number' in rule_description:
                if 'STRAS' in first_column.upper():
                    second_column_candidate = 'ORT01'
                elif 'ORT01' in first_column.upper():
                    second_column_candidate = 'STRAS'
        if not second_column_candidate:
            return None
        if table_name:
            mapped_second = self._get_mapped_column_name(table_name, second_column_candidate)
            second_column_candidate = mapped_second
        for col in columns:
            if col.upper() == second_column_candidate.upper():
                return col
        matched = self._find_column_alternative(columns, second_column_candidate, table_name)
        if matched:
            return matched
        return None

    def _apply_conditional_filter(self, df, technical_def, rule_code, table_name=None):
        """Оставляет строки, которые правило должно смотреть. Для телефона это пустой или заполненный PERSNUMBER."""
        try:
            print(f'      [FILTER] Анализ условий для {rule_code}...')
            if rule_code in ['RCCONF_39.5.2', 'RCCONF_39.3.2']:
                person_col = None
                for col in df.columns:
                    col_lower = col.lower()
                    if col_lower == 'persnumber' or col_lower == 'pers_number' or col_lower == 'person' or ('persnumber' in col_lower):
                        person_col = col
                        print(f'      [FILTER] Найдена колонка PERSNUMBER: {col}')
                        break
                if person_col:
                    mask = df[person_col].notna() & (df[person_col].astype(str).str.strip() != '') & (df[person_col].astype(str).str.strip().str.lower() != 'none') & (df[person_col].astype(str).str.strip().str.lower() != 'null')
                    filtered_df = df[mask].copy()
                    print(f'      [FILTER] Применен фильтр PERSNUMBER IS NOT NULL (заполнено) для {rule_code}: {len(filtered_df)} из {len(df)} строк')
                    if len(filtered_df) == 0:
                        print(f'      [WARN] После фильтрации (PERSNUMBER заполнено) данных нет!')
                    return filtered_df
                else:
                    print(f'      [WARN] Колонка PERSNUMBER не найдена для правила {rule_code}')
            if rule_code == 'RCCONF_39.5' and table_name and (str(table_name).strip().upper() == 'ADR2'):
                person_col = None
                for col in df.columns:
                    col_lower = col.lower()
                    if col_lower == 'persnumber' or col_lower == 'pers_number' or col_lower == 'person' or ('persnumber' in col_lower):
                        person_col = col
                        break
                if person_col:
                    mask = df[person_col].isna() | (df[person_col].astype(str).str.strip() == '') | (df[person_col].astype(str).str.strip().str.lower() == 'none')
                    df = df[mask].copy()
                    print(f'      [FILTER] Применен фильтр PERSNUMBER IS NULL для {rule_code}: {len(df)} строк')
                if not df.empty:
                    return df
                return df
            if rule_code == 'RCCONF_39.3':
                person_col = None
                for col in df.columns:
                    col_lower = col.lower()
                    if col_lower in ('persnumber', 'pers_number') or col_lower == 'person' or 'persnumber' in col_lower:
                        person_col = col
                        print(f'      [FILTER] Найдена колонка PERSNUMBER: {col}')
                        break
                if person_col:
                    pers_str = df[person_col].astype(str).str.strip()
                    pers_low = pers_str.str.lower()
                    pers_str_for_zero = pers_str.str.replace(',', '.', regex=False)
                    pers_is_zeroish = pers_str_for_zero.str.match('^-?0+(?:[.][0]+)?$', na=False)
                    mask = df[person_col].isna() | (pers_str == '') | pers_low.isin(['none', 'null', 'nan']) | pers_is_zeroish
                    filtered_df = df[mask].copy()
                    print(f'      [FILTER] RCCONF_39.3: PERSNUMBER IS NULL — {len(filtered_df)} из {len(df)} строк')
                    return filtered_df
                print(f'      [WARN] RCCONF_39.3: колонка PERSNUMBER не найдена')
                return df
            if rule_code == 'RCCONF_38.3':
                r3_user_col = None
                person_col = None
                contact_medium_col = None
                for col in df.columns:
                    col_lower = col.lower()
                    if col_lower == 'r3_user' or col_lower == 'r3user' or 'r3_user' in col_lower or ('r3user' in col_lower):
                        r3_user_col = col
                        print(f'      [FILTER] Найдена колонка R3_USER: {col}')
                    if col_lower == 'persnumber' or col_lower == 'pers_number' or col_lower == 'person' or ('persnumber' in col_lower):
                        person_col = col
                        print(f'      [FILTER] Найдена колонка PERSNUMBER: {col}')
                    if 'contact_medium' in col_lower or 'medium_type' in col_lower or 'contactmedium' in col_lower:
                        contact_medium_col = col
                        print(f'      [FILTER] Найдена колонка contact_medium_type: {col}')
                if r3_user_col and person_col:
                    mask = (df[r3_user_col].astype(str).str.strip() == '1') & (df[person_col].isna() | (df[person_col].astype(str).str.strip() == '') | (df[person_col].astype(str).str.strip().str.lower() == 'none'))
                    filtered_df = df[mask].copy()
                    print(f"      [FILTER] Применен фильтр (R3_USER='1' AND PERSNUMBER IS NULL) для {rule_code}: {len(filtered_df)} из {len(df)} строк")
                    if len(filtered_df) == 0:
                        print(f'      [WARN] После фильтрации данных нет!')
                    return filtered_df
                elif r3_user_col:
                    mask = df[r3_user_col].astype(str).str.strip() == '1'
                    filtered_df = df[mask].copy()
                    print(f"      [FILTER] Применен фильтр (только R3_USER='1') для {rule_code}: {len(filtered_df)} из {len(df)} строк")
                    return filtered_df
                elif contact_medium_col and person_col:
                    mask = (df[contact_medium_col].astype(str).str.strip().str.lower() == 'fixed_tel_number') & (df[person_col].isna() | (df[person_col].astype(str).str.strip() == '') | (df[person_col].astype(str).str.strip().str.lower() == 'none'))
                    filtered_df = df[mask].copy()
                    print(f"      [FILTER] Применен фильтр (contact_medium_type='fixed_tel_number' AND PERSNUMBER IS NULL) для {rule_code}: {len(filtered_df)} из {len(df)} строк")
                    if len(filtered_df) == 0:
                        print(f'      [WARN] После фильтрации данных нет!')
                    return filtered_df
                elif contact_medium_col:
                    mask = df[contact_medium_col].astype(str).str.strip().str.lower() == 'fixed_tel_number'
                    filtered_df = df[mask].copy()
                    print(f"      [FILTER] Применен фильтр (только contact_medium_type='fixed_tel_number') для {rule_code}: {len(filtered_df)} из {len(df)} строк")
                    return filtered_df
                elif person_col:
                    mask = df[person_col].isna() | (df[person_col].astype(str).str.strip() == '') | df[person_col].astype(str).str.strip().str.lower().isin(('none', 'null', 'nan'))
                    filtered_df = df[mask].copy()
                    print(f'      [FILTER] RCCONF_38.3: PERSNUMBER IS NULL (fallback без R3_USER) — {len(filtered_df)} из {len(df)} строк')
                    return filtered_df
                else:
                    print(f'      [WARN] RCCONF_38.3: колонки R3_USER / PERSNUMBER / contact_medium_type не найдены')
            elif rule_code == 'RCCONF_38.5':
                person_col = None
                for col in df.columns:
                    col_lower = col.lower()
                    if col_lower == 'persnumber' or col_lower == 'pers_number' or col_lower == 'person' or ('persnumber' in col_lower):
                        person_col = col
                        print(f'      [FILTER] Найдена колонка PERSNUMBER: {col}')
                        break
                if person_col:
                    mask = df[person_col].isna() | (df[person_col].astype(str).str.strip() == '') | (df[person_col].astype(str).str.strip().str.lower() == 'none')
                    filtered_df = df[mask].copy()
                    print(f'      [FILTER] Применен фильтр PERSNUMBER IS NULL для {rule_code}: {len(filtered_df)} из {len(df)} строк')
                    if len(filtered_df) == 0:
                        print(f'      [WARN] После фильтрации (PERSNUMBER IS NULL) данных нет!')
                    return filtered_df
                else:
                    print(f'      [WARN] Колонка PERSNUMBER не найдена для правила {rule_code}')
            if rule_code in ['RCCOMP_369.1', 'RCCONF_369.1']:
                source_col = None
                for col in df.columns:
                    col_lower = col.lower()
                    if col_lower == 'source' or col_lower == 'source_file' or 'source' in col_lower:
                        source_col = col
                        print(f'      [FILTER] Найдена колонка source: {col}')
                        break
                if rule_code == 'RCCOMP_369.1':
                    if source_col:
                        mask = df[source_col].astype(str).str.strip().str.lower() == 's4'
                        filtered_df = df[mask].copy()
                        print(f"      [FILTER] Применен фильтр (source='s4') для {rule_code}: {len(filtered_df)} из {len(df)} строк")
                        if len(filtered_df) == 0:
                            print(f"      [WARN] После фильтрации (source='s4') данных нет!")
                        return filtered_df
                    else:
                        print(f'      [WARN] Колонка source не найдена для правила {rule_code}')
                        return df
                elif rule_code == 'RCCONF_369.1':
                    print(f'      [FILTER] Правило {rule_code} не требует фильтрации по source, работаем со всеми данными')
                    return df
            elif rule_code == 'RCCOMP_375.1':
                person_col = None
                for col in df.columns:
                    col_lower = col.lower()
                    if col_lower == 'persnumber' or col_lower == 'pers_number' or col_lower == 'person' or ('persnumber' in col_lower):
                        person_col = col
                        break
                if person_col:
                    pers_str = df[person_col].astype(str).str.strip()
                    pers_low = pers_str.str.lower()
                    pers_str_for_zero = pers_str.str.replace(',', '.', regex=False)
                    pers_is_zeroish = pers_str_for_zero.str.match('^-?0+(?:[.][0]+)?$', na=False)
                    mask = df[person_col].isna() | (pers_str == '') | pers_low.isin(['none', 'null']) | pers_is_zeroish
                    df = df[mask].copy()
                    print(f'      [FILTER] Применен фильтр PERSNUMBER IS NULL для {rule_code}: {len(df)} строк')
                    if len(df) == 0:
                        return df
                return df
            elif rule_code == 'RCCOMP_375.1.2':
                person_col = None
                for col in df.columns:
                    col_lower = col.lower()
                    if col_lower == 'persnumber' or col_lower == 'pers_number' or col_lower == 'person' or ('persnumber' in col_lower):
                        person_col = col
                        break
                if person_col:
                    pers_str = df[person_col].astype(str).str.strip()
                    pers_low = pers_str.str.lower()
                    pers_is_zeroish = pers_str.str.match('^0+(\\.0+)?$', na=False)
                    mask = df[person_col].notna() & (pers_str != '') & ~pers_low.isin(['none', 'null']) & ~pers_is_zeroish
                    df = df[mask].copy()
                    print(f'      [FILTER] Применен фильтр PERSNUMBER IS NOT NULL для {rule_code}: {len(df)} строк')
                    if len(df) == 0:
                        return df
                return df
            elif rule_code == 'RCCONF_39.5':
                person_col = None
                for col in df.columns:
                    col_lower = col.lower()
                    if col_lower == 'persnumber' or col_lower == 'pers_number' or col_lower == 'person' or ('persnumber' in col_lower):
                        person_col = col
                        break
                if person_col:
                    mask = df[person_col].isna() | (df[person_col].astype(str).str.strip() == '') | (df[person_col].astype(str).str.strip().str.lower() == 'none')
                    df = df[mask].copy()
                    print(f'      [FILTER] Применен фильтр PERSNUMBER IS NULL для {rule_code}: {len(df)} строк')
                    if len(df) == 0:
                        return df
                return df
            elif rule_code in ['RCCONF_39.5.2', 'RCCONF_39.3.2']:
                person_col = None
                for col in df.columns:
                    col_lower = col.lower()
                    if col_lower == 'persnumber' or col_lower == 'pers_number' or col_lower == 'person' or ('persnumber' in col_lower):
                        person_col = col
                        break
                if person_col:
                    mask = df[person_col].notna() & (df[person_col].astype(str).str.strip() != '') & (df[person_col].astype(str).str.strip().str.lower() != 'none') & (df[person_col].astype(str).str.strip().str.lower() != 'null')
                    df = df[mask].copy()
                    print(f'      [FILTER] Применен фильтр PERSNUMBER IS NOT NULL для {rule_code}: {len(df)} строк')
                    if len(df) == 0:
                        return df
                return df
            return df
        except Exception as e:
            print(f'      [WARN] Ошибка в _apply_conditional_filter для {rule_code}: {e}')
            import traceback
            traceback.print_exc()
            return df

    def _get_adr6_df(self):
        try:
            adr6 = self.memory_manager.get_table('ADR6')
            if (adr6 is None or adr6.empty) and getattr(self, 'db_path', None):
                conn = connect_sqlite(self.db_path)
                tables = pd.read_sql_query("SELECT name FROM sqlite_master WHERE type='table'", conn)
                adr6_name = next((r[0] for r in tables.values if str(r[0]).strip().upper() == 'ADR6'), None)
                if adr6_name:
                    adr6 = pd.read_sql_query(f'SELECT * FROM "{adr6_name}"', conn)
                conn.close()
            if adr6 is None or adr6.empty:
                return None
            return self._apply_rule_time_column_map(adr6.copy(), 'ADR6')
        except Exception as e:
            print(f'      [WARN] _get_adr6_df: {e}')
            return None

    def _get_but020_table_for_join(self):
        but020 = self.memory_manager.get_table('BUT020')
        if (but020 is None or but020.empty) and getattr(self, 'db_path', None):
            try:
                conn = connect_sqlite(self.db_path)
                tables = pd.read_sql_query("SELECT name FROM sqlite_master WHERE type='table'", conn)
                but_name = next((r[0] for r in tables.values if str(r[0]).strip().upper() == 'BUT020'), None)
                if but_name:
                    but020 = pd.read_sql_query(f'SELECT * FROM "{but_name}"', conn)
                conn.close()
            except Exception:
                but020 = None
        if but020 is None or but020.empty:
            try:
                self.memory_manager.load_selected_tables_to_ram(['BUT020'], add_reference_tables=False)
                but020 = self.memory_manager.get_table('BUT020')
            except Exception:
                but020 = None
        if but020 is None or but020.empty:
            return None
        cached = getattr(self, '_but020_mapped_df', None)
        if cached is not None and not cached.empty:
            return cached
        mapped = self._apply_rule_time_column_map(but020.copy(), 'BUT020')
        self._but020_mapped_df = mapped
        return mapped

    def _get_cached_but020_partner_lookup(self, *, optional_leading_zeros: bool=False) -> dict:
        """Build BUT020 addr→PARTNER dict once per process (std / opt00 variants)."""
        if not hasattr(self, '_but020_partner_lookup_cache') or self._but020_partner_lookup_cache is None:
            self._but020_partner_lookup_cache = {}
        key = 'opt00' if optional_leading_zeros else 'std'
        if key in self._but020_partner_lookup_cache:
            return self._but020_partner_lookup_cache[key]
        but020_df = self._get_but020_table_for_join()
        if but020_df is None or but020_df.empty:
            self._but020_partner_lookup_cache[key] = {}
            return {}
        addr_but, partner_but = self._resolve_but020_join_columns(but020_df)
        if not addr_but or not partner_but:
            self._but020_partner_lookup_cache[key] = {}
            return {}
        lookup = self._build_but020_partner_lookup(
            but020_df, addr_but, partner_but, optional_leading_zeros=optional_leading_zeros,
        )
        self._but020_partner_lookup_cache[key] = lookup
        print(f'      [CACHE] BUT020 partner lookup ({key}): {len(lookup):,} keys')
        return lookup

    def _resolve_addrnumber_column(self, df, table_name='ADRC'):
        if df is None or df.empty:
            return None
        # LOT_GC_ADR: явный ADRNR (не Addr. No. из ADRC)
        if self._is_lot_gc_adr_table(table_name):
            for cand in ('ADRNR', 'ADDRNUMBER', 'Addr. No.', 'Addr__No_'):
                col = self._resolve_column_for_rule(df, cand, table_name)
                if col and col in df.columns:
                    return col
            for c in df.columns:
                cu = str(c).strip().upper().replace(' ', '').replace('_', '').replace('.', '')
                if cu in ('ADRNR', 'ADDRNUMBER', 'ADDRNO', 'ADDRNR'):
                    return c
        col = self._resolve_column_for_rule(df, 'ADDRNUMBER', table_name)
        if col:
            return col
        for c in df.columns:
            cu = str(c).strip().upper().replace(' ', '').replace('_', '')
            if cu in ('ADDRNUMBER', 'ADRNR', 'ADDRNRADRC', 'ADDRNO') or ('ADDR' in cu and 'NO' in cu):
                return c
        return next((c for c in df.columns if 'ADDRNUMBER' in str(c).upper()), None)

    def _addr_digits_series(self, series: pd.Series) -> pd.Series:
        """Только цифры адреса; пустые/мусор → '' (без исключений)."""
        try:
            s = series.astype(str).str.strip()
            s = s.mask(series.isna(), '')
            s = s.str.replace('\\.0$', '', regex=True)
            bad = s.str.lower().isin({'', 'nan', 'none', 'null', 'na', '<na>'})
            s = s.where(~bad, '')
            return s.str.replace('\\D+', '', regex=True).fillna('')
        except Exception:
            return pd.Series([''] * (len(series) if series is not None else 0), index=getattr(series, 'index', None))

    def _addr_key_variants_series(self, digits: pd.Series, *, optional_leading_zeros: bool=False) -> list:
        """Варианты ключа Addr: as-is, lstrip0, zfill10, опционально +00 для LOT_GC_ADR."""
        variants = []
        d = digits.fillna('').astype(str)
        variants.append(d)
        stripped = d.str.lstrip('0')
        stripped = stripped.mask(stripped.eq('') & d.ne(''), '0')
        stripped = stripped.where(d.ne(''), '')
        variants.append(stripped)
        z10 = d.apply(lambda x: x.zfill(10) if x else '')
        variants.append(z10)
        if optional_leading_zeros:
            # В LOT_GC_ADR часто нет ведущих двух нулей — пробуем добавить
            with00 = d.where(d.eq('') | d.str.startswith('00'), '00' + d)
            variants.append(with00)
            variants.append(with00.apply(lambda x: x.zfill(10) if x else ''))
            # и наоборот: если есть 00 — вариант без них
            no00 = d.where(~d.str.startswith('00') | (d.str.len() <= 2) | d.eq(''), d.str.slice(2))
            variants.append(no00)
            variants.append(no00.apply(lambda x: x.zfill(10) if x else ''))
        return variants

    def _build_but020_partner_lookup(self, but020_df, addr_but, partner_but, *, optional_leading_zeros: bool=False) -> dict:
        """dict: addr_key_variant -> PARTNER (первый wins). Без raise."""
        lookup = {}
        try:
            dig = self._addr_digits_series(but020_df[addr_but])
            partners = but020_df[partner_but]
            for keys in self._addr_key_variants_series(dig, optional_leading_zeros=optional_leading_zeros):
                for k, p in zip(keys.tolist(), partners.tolist()):
                    if not k:
                        continue
                    if k in lookup:
                        continue
                    if p is None or (isinstance(p, float) and pd.isna(p)):
                        continue
                    ps = str(p).strip()
                    if not ps or ps.lower() in {'nan', 'none', 'null', 'na'}:
                        continue
                    lookup[k] = p
        except Exception as e:
            print(f'      [WARN] BUT020 lookup build failed: {e}')
        return lookup

    def _map_partner_via_but020_lookup(self, addr_series: pd.Series, lookup: dict, *, optional_leading_zeros: bool=False) -> pd.Series:
        """Сопоставить адреса с PARTNER по вариантам ключа; без ошибок при несовпадении длины/нулей."""
        out = pd.Series(pd.NA, index=addr_series.index, dtype='object')
        if not lookup:
            return out
        try:
            dig = self._addr_digits_series(addr_series)
            for keys in self._addr_key_variants_series(dig, optional_leading_zeros=optional_leading_zeros):
                mapped = keys.map(lookup)
                need = out.isna() | (out.astype(str).str.strip() == '') | (out.astype(str).str.strip().str.lower() == 'nan')
                hit = mapped.notna() & (mapped.astype(str).str.strip() != '')
                take = need & hit
                if take.any():
                    out = out.where(~take, mapped)
        except Exception as e:
            print(f'      [WARN] BUT020 partner map failed: {e}')
        return out

    def _resolve_but020_join_columns(self, but020_df):
        if but020_df is None or but020_df.empty:
            return (None, None)
        addr_col = self._resolve_column_for_rule(but020_df, 'ADDRNUMBER', 'BUT020')
        if not addr_col:
            addr_col = next((c for c in but020_df.columns if 'ADDRNUMBER' in str(c).upper() or str(c).upper() == 'ADRNR'), None)
        if not addr_col:
            addr_col = next((c for c in but020_df.columns if 'ADDR' in str(c).upper() and ('NO' in str(c).upper() or 'NR' in str(c).upper())), None)
        partner_col = self._resolve_column_for_rule(but020_df, 'PARTNER', 'BUT020')
        if not partner_col:
            partner_col = next((c for c in but020_df.columns if str(c).strip().upper() == 'PARTNER'), None)
        if not partner_col:
            partner_col = next((c for c in but020_df.columns if 'BUSINESS' in str(c).upper() and 'PARTNER' in str(c).upper()), None)
        return (addr_col, partner_col)

    def _merge_adrc_partner_from_but020(self, df, table_name, rule_code=None):
        """ADRC/ADR2/ADR6 Addr. No. = BUT020 Addr. No. -> Business Partner (KUNNR/Customer)."""
        if df is None or df.empty:
            return (df, None)
        existing = next((c for c in df.columns if str(c).strip().upper() == 'PARTNER'), None)
        if existing and self._non_empty_key_count(df[existing]) > 0:
            print(f'      [CACHE] {rule_code or table_name}: PARTNER уже есть — BUT020 skip')
            return (df, existing)
        out = self._apply_rule_time_column_map(df.copy(), table_name or 'ADRC')
        addr_col = self._resolve_addrnumber_column(out, table_name or 'ADRC')
        if not addr_col:
            print(f'      [WARN] {rule_code or table_name}: колонка Addr. No. / ADDRNUMBER не найдена в {table_name} (колонки: {[c for c in out.columns if "ADDR" in str(c).upper()][:8]})')
            return (out, None)
        but020_df = self._get_but020_table_for_join()
        if but020_df is None or but020_df.empty:
            print(f'      [WARN] {rule_code or table_name}: таблица BUT020 не найдена или пуста')
            return (out, None)
        addr_but, partner_but = self._resolve_but020_join_columns(but020_df)
        if not addr_but or not partner_but:
            print(f'      [WARN] {rule_code or table_name}: в BUT020 не найдены Addr. No. и Business Partner (колонки: {list(but020_df.columns)[:10]})')
            return (out, None)
        # ADRC/ADR2/ADR6: zfill(10) variants without optional +00
        lookup = self._get_cached_but020_partner_lookup(optional_leading_zeros=False)
        out['PARTNER'] = self._map_partner_via_but020_lookup(out[addr_col], lookup, optional_leading_zeros=False)
        join_col = 'PARTNER'
        pf = int(out[join_col].astype(str).str.strip().ne('').sum()) if join_col in out.columns else 0
        print(f'      [JOIN] {rule_code or table_name}: {table_name}.[{addr_col}] = BUT020.[{addr_but}] -> Business Partner [{partner_but}]: заполнено {pf:,}/{len(out):,}')
        return (out, join_col)

    def _merge_lot_gc_adr_partner_from_but020(self, df, table_name, rule_code=None):
        """LOT_GC_ADR.ADRNR = BUT020.Addr.No. -> PARTNER. Опционально +ведущие 00."""
        if df is None or df.empty:
            return (df, None)
        try:
            existing = next((c for c in df.columns if str(c).strip().upper() == 'PARTNER'), None)
            if existing and self._non_empty_key_count(df[existing]) > 0:
                print(f'      [CACHE] {rule_code or table_name}: PARTNER уже есть — BUT020 skip')
                return (df, existing)
            out = self._apply_rule_time_column_map(df.copy(), table_name or '/LOT/GC_ADR')
            addr_col = self._resolve_addrnumber_column(out, table_name or '/LOT/GC_ADR')
            if not addr_col:
                print(f'      [WARN] {rule_code or table_name}: в LOT_GC_ADR не найдена колонка ADRNR')
                return (out, None)
            but020_df = self._get_but020_table_for_join()
            if but020_df is None or but020_df.empty:
                print(f'      [WARN] {rule_code or table_name}: таблица BUT020 не найдена или пуста')
                return (out, None)
            addr_but, partner_but = self._resolve_but020_join_columns(but020_df)
            if not addr_but or not partner_but:
                print(f'      [WARN] {rule_code or table_name}: в BUT020 не найдены Addr. No. / PARTNER (колонки: {list(but020_df.columns)[:10]})')
                return (out, None)
            lookup = self._get_cached_but020_partner_lookup(optional_leading_zeros=True)
            out['PARTNER'] = self._map_partner_via_but020_lookup(out[addr_col], lookup, optional_leading_zeros=True)
            join_col = 'PARTNER'
            dig = self._addr_digits_series(out[addr_col])
            n_addr = int((dig != '').sum())
            pf = self._non_empty_key_count(out[join_col])
            print(
                f'      [JOIN] {rule_code or table_name}: LOT_GC_ADR.[{addr_col}/ADRNR] = BUT020.[{addr_but}/Addr.No.] '
                f'-> PARTNER [{partner_but}]: matched {pf:,}/{len(out):,} (ADRNR filled {n_addr:,}; optional leading 00 enabled)'
            )
            return (out, join_col)
        except Exception as e:
            print(f'      [WARN] {rule_code or table_name}: LOT_GC_ADR→BUT020 join failed (no hard error): {e}')
            return (df, None)

    def _join_kna1_ktokd_lot_gc_adr_via_but020(self, df, table_name='/LOT/GC_ADR', rule_code='RCCONF_383.1'):
        """LOT_GC_ADR.ADRNR -> BUT020.PARTNER -> KNA1.KTOKD (как RCCONF_24.1 для ADRC)."""
        if df is None or df.empty:
            return df
        if self._find_account_group_column(df):
            print(f'      [CACHE] {rule_code}: account_group_code уже есть — LOT→BUT020→KNA1 skip')
            return df
        print(f'      [JOIN] [{self.CHECKER_BUILD_ID}] {rule_code}: LOT_GC_ADR.[ADRNR] -> BUT020.[Addr. No.] -> KNA1.[KTOKD]')
        out = self._drop_kna1_account_group_columns(df)
        out, join_col = self._merge_lot_gc_adr_partner_from_but020(out, table_name, rule_code)
        if not join_col or join_col not in out.columns:
            print(f'      [WARN] {rule_code}: не удалось получить PARTNER через BUT020')
            return out
        if self._is_blocked_kna1_join_column(join_col):
            print(f'      [ERROR] {rule_code}: колонка {join_col} не может использоваться для JOIN с KNA1')
            return out
        partner_filled = self._non_empty_key_count(out[join_col])
        if partner_filled == 0:
            print(f'      [WARN] {rule_code}: PARTNER пустой после LOT_GC_ADR->BUT020 (колонка {join_col})')
            return out
        if self._get_table_for_rules('KNA1') is None or self._get_table_for_rules('KNA1').empty:
            print(f'      [INFO] KNA1 отсутствует в RAM для {rule_code} — загружаем...')
            try:
                self.memory_manager.load_selected_tables_to_ram(['KNA1'], add_reference_tables=False)
                setattr(self, '_kna1_ktokd_lookup_df', None)
            except Exception as e:
                print(f'      [WARN] Не удалось загрузить KNA1: {e}')
        return self._merge_kna1_account_group_from_lookup(out, table_name or '/LOT/GC_ADR', rule_code, join_col)

    def _norm_partner_guid_key(self, v) -> str:
        if v is None or (isinstance(v, float) and pd.isna(v)):
            return ''
        s = str(v).strip().upper()
        if s.endswith('.0') and s[:-2].isdigit():
            s = s[:-2]
        if s in ('', 'NONE', 'NULL', 'NAN', 'NA', '<NA>'):
            return ''
        # GUID compare: ignore hyphens/braces
        return s.replace('-', '').replace('{', '').replace('}', '')

    def _resolve_ausp_partner_guid_column(self, df):
        if df is None or df.empty:
            return None
        for c in df.columns:
            cu = str(c).strip().upper().replace(' ', '').replace('_', '')
            if cu in ('PARTNERGUID',) or cu.endswith('PARTNERGUID'):
                return c
        hit = next((c for c in df.columns if 'PARTNER_GUID' in str(c).upper() or str(c).upper() == 'PARTNERGUID'), None)
        if hit:
            return hit
        # fallback: OBJEK sometimes holds partner GUID in classification dumps
        return next((c for c in df.columns if str(c).strip().upper() == 'OBJEK'), None)

    def _get_but000_table_for_join(self):
        but000 = self.memory_manager.get_table('BUT000')
        if (but000 is None or but000.empty) and getattr(self, 'db_path', None):
            try:
                conn = connect_sqlite(self.db_path)
                tables = pd.read_sql_query("SELECT name FROM sqlite_master WHERE type='table'", conn)
                but_name = next((r[0] for r in tables.values if str(r[0]).strip().upper() == 'BUT000'), None)
                if but_name:
                    but000 = pd.read_sql_query(f'SELECT * FROM "{but_name}"', conn)
                conn.close()
            except Exception:
                but000 = None
        if but000 is None or but000.empty:
            try:
                self.memory_manager.load_selected_tables_to_ram(['BUT000'], add_reference_tables=False)
                but000 = self.memory_manager.get_table('BUT000')
            except Exception:
                but000 = None
        if but000 is None or but000.empty:
            return None
        cached = getattr(self, '_but000_mapped_df', None)
        if cached is not None and not cached.empty:
            return cached
        mapped = self._apply_rule_time_column_map(but000.copy(), 'BUT000')
        self._but000_mapped_df = mapped
        return mapped

    def _get_cached_but000_partner_guid_lookup(self) -> dict:
        """PARTNER_GUID (normalized) -> PARTNER, once per process."""
        cached = getattr(self, '_but000_partner_guid_lookup', None)
        if cached is not None:
            return cached
        but000_df = self._get_but000_table_for_join()
        if but000_df is None or but000_df.empty:
            self._but000_partner_guid_lookup = {}
            return {}
        pg_col = self._resolve_ausp_partner_guid_column(but000_df)
        if not pg_col:
            pg_col = next((c for c in but000_df.columns if 'PARTNER_GUID' in str(c).upper() or str(c).upper() == 'PARTNERGUID'), None)
        partner_col = next((c for c in but000_df.columns if str(c).strip().upper() == 'PARTNER'), None)
        if not partner_col:
            partner_col = self._resolve_column_for_rule(but000_df, 'PARTNER', 'BUT000')
        if not pg_col or not partner_col:
            print(f'      [WARN] BUT000: нет PARTNER_GUID/PARTNER (колонки: {list(but000_df.columns)[:12]})')
            self._but000_partner_guid_lookup = {}
            return {}
        lookup = {}
        keys = but000_df[pg_col].apply(self._norm_partner_guid_key)
        partners = but000_df[partner_col]
        for k, p in zip(keys.tolist(), partners.tolist()):
            if not k or k in lookup:
                continue
            if p is None or (isinstance(p, float) and pd.isna(p)):
                continue
            ps = str(p).strip()
            if not ps or ps.lower() in {'nan', 'none', 'null', 'na'}:
                continue
            lookup[k] = p
        self._but000_partner_guid_lookup = lookup
        print(f'      [CACHE] BUT000 PARTNER_GUID->PARTNER lookup: {len(lookup):,} keys (via [{pg_col}]->[{partner_col}])')
        return lookup

    def _merge_ausp_partner_from_but000(self, df, table_name, rule_code=None):
        """AUSP.PARTNER_GUID = BUT000.PARTNER_GUID -> PARTNER (для JOIN с KNA1)."""
        if df is None or df.empty:
            return (df, None)
        existing = next((c for c in df.columns if str(c).strip().upper() == 'PARTNER'), None)
        if existing and self._non_empty_key_count(df[existing]) > 0:
            print(f'      [CACHE] {rule_code or table_name}: PARTNER уже есть — BUT000 skip')
            return (df, existing)
        out = self._apply_rule_time_column_map(df.copy(), table_name or 'AUSP')
        pg_col = self._resolve_ausp_partner_guid_column(out)
        if not pg_col:
            print(
                f'      [WARN] {rule_code or table_name}: PARTNER_GUID/OBJEK не найден в {table_name} '
                f'(колонки: {[c for c in out.columns if "PARTNER" in str(c).upper() or "OBJEK" in str(c).upper()][:8]})'
            )
            return (out, None)
        lookup = self._get_cached_but000_partner_guid_lookup()
        if not lookup:
            print(f'      [WARN] {rule_code or table_name}: BUT000 lookup пуст — PARTNER не подтянут')
            return (out, None)
        keys = out[pg_col].apply(self._norm_partner_guid_key)
        out['PARTNER'] = keys.map(lookup)
        join_col = 'PARTNER'
        pf = self._non_empty_key_count(out[join_col])
        print(
            f'      [JOIN] {rule_code or table_name}: {table_name}.[{pg_col}] = BUT000.PARTNER_GUID '
            f'-> PARTNER: заполнено {pf:,}/{len(out):,}'
        )
        return (out, join_col)

    def _join_kna1_ktokd_ausp_via_but000(self, df, table_name='AUSP', rule_code='AUSP'):
        """AUSP.PARTNER_GUID -> BUT000.PARTNER -> KNA1.KTOKD (dm_customer_general scope)."""
        if df is None or df.empty:
            return df
        if self._find_account_group_column(df):
            print(f'      [CACHE] {rule_code}: account_group_code уже есть — AUSP->BUT000->KNA1 skip')
            return df
        print(f'      [JOIN] [{self.CHECKER_BUILD_ID}] {rule_code}: AUSP.[PARTNER_GUID] -> BUT000.[PARTNER] -> KNA1.[KTOKD]')
        out = self._drop_kna1_account_group_columns(df)
        out, join_col = self._merge_ausp_partner_from_but000(out, table_name, rule_code)
        if not join_col or join_col not in out.columns:
            print(f'      [WARN] {rule_code}: не удалось получить PARTNER через BUT000')
            return out
        if self._is_blocked_kna1_join_column(join_col):
            print(f'      [ERROR] {rule_code}: колонка {join_col} не может использоваться для JOIN с KNA1')
            return out
        partner_filled = self._non_empty_key_count(out[join_col])
        if partner_filled == 0:
            print(f'      [WARN] {rule_code}: PARTNER пустой после AUSP->BUT000 (колонка {join_col})')
            return out
        kna1 = self._get_table_for_rules('KNA1')
        if kna1 is None or kna1.empty:
            print(f'      [INFO] KNA1 отсутствует в RAM для {rule_code} — загружаем...')
            try:
                self.memory_manager.load_selected_tables_to_ram(['KNA1'], add_reference_tables=False)
                setattr(self, '_kna1_ktokd_lookup_df', None)
            except Exception as e:
                print(f'      [WARN] Не удалось загрузить KNA1: {e}')
        return self._merge_kna1_account_group_from_lookup(out, table_name or 'AUSP', rule_code, join_col)

    def _attach_partner_from_but020_by_addr(self, df, addr_col, log_prefix=''):
        """Подтянуть PARTNER из BUT020 по ADDRNUMBER (с маппингом Addr__No_/Business_Partner)."""
        if df is None or df.empty or not addr_col or addr_col not in df.columns:
            return df
        existing = next((c for c in df.columns if str(c).strip().upper() == 'PARTNER'), None)
        if existing and self._non_empty_key_count(df[existing]) > 0:
            return df
        but020_df = self._get_but020_table_for_join()
        if but020_df is None or but020_df.empty:
            return df
        addr_but, partner_but = self._resolve_but020_join_columns(but020_df)
        if not addr_but or not partner_but:
            return df
        try:
            lookup = self._get_cached_but020_partner_lookup(optional_leading_zeros=True)
            out = df.copy()
            out['PARTNER'] = self._map_partner_via_but020_lookup(out[addr_col], lookup, optional_leading_zeros=True)
            if log_prefix and 'PARTNER' in out.columns:
                print(f'{log_prefix} PARTNER из BUT020: {self._non_empty_key_count(out["PARTNER"]):,} из {len(out):,}')
            return out
        except Exception as e:
            print(f'{log_prefix}[WARN] BUT020 attach failed: {e}')
            return df

    def _ensure_tables_for_rule(self, table_names, rule_code=''):
        """Дочитывает из базы таблицы, без которых это правило не посчитать."""
        mm = getattr(self, 'memory_manager', None)
        if mm is None:
            return
        ready = []
        for name in table_names:
            key = str(name).strip().upper()
            if not key:
                continue
            ok = False
            if hasattr(mm, 'ensure_table_loaded'):
                try:
                    ok = bool(mm.ensure_table_loaded(key, reload_if_empty=True))
                except TypeError:
                    ok = bool(mm.ensure_table_loaded(key))
                except Exception as e:
                    print(f'      [WARN] {rule_code}: догрузка {key}: {e}')
            if not ok and hasattr(mm, 'load_selected_tables_to_ram'):
                try:
                    mm.load_selected_tables_to_ram([key], add_reference_tables=False)
                    ok = bool(mm.table_exists(key)) if hasattr(mm, 'table_exists') else True
                except Exception as e:
                    print(f'      [WARN] {rule_code}: догрузка {key}: {e}')
            cache = getattr(self, '_rule_time_column_cache', None)
            if isinstance(cache, dict):
                cache.pop(key, None)
            if key == 'BUT020':
                self._but020_mapped_df = None
                self._but020_partner_lookup_cache = {}
            if ok:
                ready.append(key)
        if rule_code:
            print(f'      [LOAD] {rule_code}: зависимости {", ".join(ready) if ready else "не найдены в БД"}')

    def _ensure_adr2_partner(self, df, rule_code):
        """Подставляет номер клиента к строке ADR2 через адрес в BUT020."""
        if df is None or df.empty:
            return df
        partner_col = next((c for c in df.columns if str(c).strip().upper() == 'PARTNER'), None)
        if partner_col and self._non_empty_key_count(df[partner_col]) > 0:
            if partner_col != 'PARTNER':
                df = df.rename(columns={partner_col: 'PARTNER'})
            return df
        addr_col = self._resolve_addrnumber_column(df, 'ADR2')
        if not addr_col:
            return df
        out = self._attach_partner_from_but020_by_addr(df, addr_col, log_prefix=f'      [{rule_code}]')
        partner_col = next((c for c in out.columns if str(c).strip().upper() == 'PARTNER'), None)
        if partner_col and self._non_empty_key_count(out[partner_col]) > 0:
            return out
        merged, _col = self._merge_adrc_partner_from_but020(out, 'ADR2', rule_code)
        return merged

    def _load_knvv_for_rules_join(self):
        knvv = self._get_table_for_rules('KNVV')
        if (knvv is None or knvv.empty) and getattr(self, 'db_path', None):
            try:
                self.memory_manager.load_selected_tables_to_ram(['KNVV'], add_reference_tables=False)
                knvv = self._get_table_for_rules('KNVV')
            except Exception:
                knvv = self._get_table_for_rules('KNVV')
        if (knvv is None or knvv.empty) and getattr(self, 'db_path', None):
            try:
                conn = connect_sqlite(self.db_path)
                tables = pd.read_sql_query("SELECT name FROM sqlite_master WHERE type='table'", conn)
                knvv_name = next((r[0] for r in tables.values if str(r[0]).strip().upper() == 'KNVV'), None)
                if knvv_name:
                    knvv = pd.read_sql_query(f'SELECT * FROM "{knvv_name}"', conn)
                conn.close()
            except Exception:
                knvv = None
        if knvv is not None and (not knvv.empty):
            return self._apply_rule_time_column_map(knvv.copy(), 'KNVV')
        return knvv

    def _enrich_adr2_errors_with_knvv_so_dc_div(self, error_df, rule_code, log_prefix=''):
        """Ошибки ADR2: PARTNER (BUT020) → KTOKD (KNA1) → DChl/Dv (KNVV). Без фильтрации."""
        if error_df is None or error_df.empty:
            return error_df
        out = error_df.copy()
        partner_col = next((c for c in out.columns if str(c).upper() == 'PARTNER'), None)
        if partner_col is None:
            acol = next((c for c in out.columns if 'ADDRNUMBER' in str(c).upper()), None)
            if acol is not None:
                out = self._attach_partner_from_but020_by_addr(out, acol, log_prefix=log_prefix)
                partner_col = next((c for c in out.columns if str(c).upper() == 'PARTNER'), None)
        if partner_col is None:
            print(f'{log_prefix}[WARN] {rule_code}: PARTNER не найден — KTOKD/DChl/Dv не добавлены')
            return out
        out['_partner_key'] = out[partner_col].apply(self._norm_customer_partner_key)

        # 1) KTOKD (Group) из KNA1 по PARTNER = Customer
        for c in ('KTOKD', 'Group', 'Group_1'):
            out = out.drop(columns=[c], errors='ignore')
        try:
            kna1_lookup = self._build_kna1_ktokd_lookup(force_reload=False)
            if kna1_lookup is not None and (not kna1_lookup.empty) and 'KTOKD' in kna1_lookup.columns:
                kna1_join = kna1_lookup.rename(columns={'_join_key': '_partner_key'})[['_partner_key', 'KTOKD']].drop_duplicates(subset=['_partner_key'], keep='first')
                out = out.merge(kna1_join, on='_partner_key', how='left')
                ktokd_filled = int(out['KTOKD'].astype(str).str.strip().ne('').sum()) if 'KTOKD' in out.columns else 0
                print(f'{log_prefix}[INFO] {rule_code}: KTOKD из KNA1 по PARTNER: заполнено {ktokd_filled:,} из {len(out):,}')
            else:
                out['KTOKD'] = None
                print(f'{log_prefix}[WARN] {rule_code}: KNA1 пуста — KTOKD не добавлен')
        except Exception as e:
            out['KTOKD'] = None
            print(f'{log_prefix}[WARN] {rule_code}: ошибка JOIN KNA1.KTOKD: {e}')

        # 2) DChl / Dv из KNVV по PARTNER = Customer (предпочитаем 01-01)
        for c in ('DChl', 'Dv', 'VTWEG', 'SPART', 'VKORG', 'AUFSD_KNVV'):
            out = out.drop(columns=[c], errors='ignore')
        knvv_df = self._load_knvv_for_rules_join()
        if knvv_df is None or knvv_df.empty:
            out['DChl'] = None
            out['Dv'] = None
            print(f'{log_prefix}[WARN] {rule_code}: KNVV пуста — DChl/Dv не добавлены')
            out = out.drop(columns=['_partner_key'], errors='ignore')
            return self._reorder_adr2_export_partner_group_dchl(out, partner_col)
        kunnr_col = self._pick_best_kunnr_column(knvv_df, 'KNVV')
        vtweg_col = self._resolve_column_for_rule(knvv_df, 'VTWEG', 'KNVV')
        spart_col = self._resolve_column_for_rule(knvv_df, 'SPART', 'KNVV')
        if not kunnr_col:
            out['DChl'] = None
            out['Dv'] = None
            print(f'{log_prefix}[WARN] {rule_code}: в KNVV не найден Customer/KUNNR')
            out = out.drop(columns=['_partner_key'], errors='ignore')
            return self._reorder_adr2_export_partner_group_dchl(out, partner_col)
        pick_cols = [c for c in (kunnr_col, vtweg_col, spart_col) if c and c in knvv_df.columns]
        knvv_pick = knvv_df[pick_cols].copy()
        knvv_pick['_partner_key'] = knvv_pick[kunnr_col].apply(self._norm_customer_partner_key)
        knvv_pick = knvv_pick[knvv_pick['_partner_key'] != ''].copy()
        if vtweg_col and spart_col and vtweg_col in knvv_pick.columns and (spart_col in knvv_pick.columns):
            vt = self._norm_knvv_so_code_series(knvv_pick[vtweg_col])
            sp = self._norm_knvv_so_code_series(knvv_pick[spart_col])
            knvv_pick['_prio'] = ((vt == '01') & (sp == '01')).astype(int)
            knvv_pick = knvv_pick.sort_values('_prio', ascending=False)
        knvv_pick = knvv_pick.drop_duplicates(subset=['_partner_key'], keep='first')
        rename_map = {}
        if vtweg_col and vtweg_col in knvv_pick.columns:
            rename_map[vtweg_col] = 'DChl'
        if spart_col and spart_col in knvv_pick.columns:
            rename_map[spart_col] = 'Dv'
        knvv_join = knvv_pick.rename(columns=rename_map)
        export_cols = ['_partner_key'] + [c for c in ('DChl', 'Dv') if c in knvv_join.columns]
        knvv_join = knvv_join[export_cols].drop_duplicates(subset=['_partner_key'], keep='first')
        out = out.merge(knvv_join, on='_partner_key', how='left')
        out = out.drop(columns=['_partner_key'], errors='ignore')
        dchl_filled = int(out['DChl'].notna().sum()) if 'DChl' in out.columns else 0
        print(f'{log_prefix}[INFO] {rule_code}: DChl/Dv из KNVV по PARTNER: заполнено DChl у {dchl_filled:,} из {len(out):,}')
        return self._reorder_adr2_export_partner_group_dchl(out, partner_col)

    def _reorder_adr2_export_partner_group_dchl(self, df, partner_col):
        """PARTNER → KTOKD → DChl → Dv сразу после ключей адреса."""
        if df is None or df.empty:
            return df
        preferred = []
        for name in (partner_col, 'PARTNER', 'KTOKD', 'DChl', 'Dv'):
            if name and name in df.columns and name not in preferred:
                preferred.append(name)
        if not preferred:
            return df
        rest = [c for c in df.columns if c not in preferred]
        # PARTNER/KTOKD/DChl/Dv сразу после ADDRNUMBER/PERSNUMBER, если они есть
        front = []
        for c in rest:
            cu = str(c).upper()
            if 'ADDRNUMBER' in cu or 'PERSNUMBER' in cu or cu in ('CLIENT', 'DATE_FROM', 'DATE_TO', 'CONSNUMBER'):
                front.append(c)
            else:
                break
        mid = [c for c in rest if c not in front]
        return df[front + preferred + mid]

    def _ensure_adr2_has_partner(self, df, rule_code):
        if df is None or df.empty:
            return df
        addr_col = self._resolve_addrnumber_column(df, 'ADR2') or next((c for c in df.columns if 'ADDRNUMBER' in str(c).upper()), None)
        partner_col = next((c for c in df.columns if str(c).upper() == 'PARTNER'), None)
        if not addr_col or partner_col:
            return df
        try:
            but020 = self._get_but020_table_for_join()
            if but020 is None or but020.empty:
                return df
            addr_but, partner_but = self._resolve_but020_join_columns(but020)
            if not addr_but or not partner_but:
                return df
            j = lambda x: str(x).strip().lstrip('0') or '0'
            df = df.copy()
            df['_ak'] = df[addr_col].apply(j)
            but_join = but020[[addr_but, partner_but]].copy()
            but_join['_ak'] = but_join[addr_but].apply(j)
            but_join = but_join.drop_duplicates(subset=['_ak'])
            df = df.merge(but_join[['_ak', partner_but]], on='_ak', how='left')
            df = df.drop(columns=['_ak'], errors='ignore')
            if partner_but not in df.columns:
                return df
            if partner_but != 'PARTNER':
                df = df.rename(columns={partner_but: 'PARTNER'})
            return df
        except Exception as e:
            print(f'      [WARN] _ensure_adr2_has_partner для {rule_code}: {e}')
            return df

    def _build_adr2_rccomp_37512_export_df(self, df_adr2, rule_code='RCCOMP_375.1.2'):
        if df_adr2 is None or df_adr2.empty:
            return None
        try:
            person_col = None
            for col in df_adr2.columns:
                c = str(col).lower()
                if c == 'persnumber' or c == 'pers_number' or 'persnumber' in c:
                    person_col = col
                    break
            if person_col is not None:
                mask = df_adr2[person_col].notna() & (df_adr2[person_col].astype(str).str.strip() != '') & (df_adr2[person_col].astype(str).str.strip().str.lower() != 'none') & (df_adr2[person_col].astype(str).str.strip().str.lower() != 'null')
                df_adr2 = df_adr2[mask].copy()
                if df_adr2.empty:
                    return None
            df = self._filter_adr2_non_blocked_customers(df_adr2, rule_code, 'ADR2')
            if df is None or df.empty:
                return None
            addr_col = next((c for c in df.columns if 'ADDRNUMBER' in str(c).upper()), None)
            partner_col = next((c for c in df.columns if str(c).upper() == 'PARTNER'), None)
            if not addr_col:
                partner_col = next((c for c in df.columns if 'PARTNER' in str(c).upper()), None)
            aufsd_col = next((c for c in df.columns if 'AUFSD' in str(c).upper()), None)
            if not addr_col or not partner_col:
                return None
            cols = [addr_col, partner_col]
            if aufsd_col:
                cols.append(aufsd_col)
            out = df[cols].copy()
            out.columns = ['ADDRNUMBER', 'PARTNER', 'AUFSD'] if aufsd_col else ['ADDRNUMBER', 'PARTNER']
            if not aufsd_col:
                out['AUFSD'] = ''
            return out
        except Exception as e:
            print(f'      [WARN] _build_adr2_rccomp_37512_export_df: {e}')
            return None

    def _filter_adr2_non_blocked_customers(self, df, rule_code, table_name=None):
        """ADR2 mobile/contact rules: exclude KNA1 central order block E,G,SP,R,U; для 375.1 / 39.3 / 39.5 ещё и S."""
        return self._filter_adr2_rccomp_375_1_scope_by_kna1_aufsd(df, rule_code, table_name)

    def _dedupe_adr2_by_partner(self, df, partner_col=None, log_prefix=''):
        """В отчёте по телефону один клиент остаётся одной строкой."""
        if df is None or df.empty:
            return df
        if not partner_col:
            partner_col = self._find_partner_column(df, table_name='ADR2')
        if not partner_col or partner_col not in df.columns:
            addr_col = self._resolve_addrnumber_column(df, 'ADR2') or next((c for c in df.columns if 'ADDRNUMBER' in str(c).upper()), None)
            if addr_col:
                df = self._attach_partner_from_but020_by_addr(df, addr_col)
                partner_col = self._find_partner_column(df, table_name='ADR2')
        if not partner_col or partner_col not in df.columns:
            return df
        out = df.copy()
        out['_partner_key'] = out[partner_col].apply(self._norm_customer_partner_key)
        out = out[out['_partner_key'] != ''].copy()
        before = len(out)
        out = out.drop_duplicates(subset=['_partner_key'], keep='first')
        out = out.drop(columns=['_partner_key'], errors='ignore')
        dropped = before - len(out)
        if dropped > 0 and log_prefix:
            print(f'{log_prefix}Убраны дубли по PARTNER: {dropped:,} (осталось {len(out):,})')
        return out

    def _filter_adr2_rccomp_375_1_scope_by_kna1_aufsd(self, df, rule_code, table_name=None):
        """ADR2: central KNA1.AUFSD. Блок S снимается только для RCCOMP_375.1, RCCONF_39.3, RCCONF_39.5."""
        if table_name and str(table_name).strip().upper() != 'ADR2':
            return df
        try:

            def _norm_key(series: pd.Series) -> pd.Series:
                s = series.astype(str).str.strip()
                s = s.str.replace('\\.0$', '', regex=True)
                s = s.str.replace('\\D+', '', regex=True)
                return s.str.zfill(10)
            addr_col = self._resolve_addrnumber_column(df, 'ADR2')
            if not addr_col:
                print(f'      [FILTER] Колонка ADDRNUMBER не найдена в ADR2 для {rule_code}')
                return df
            but020 = self._get_but020_table_for_join()
            if but020 is None or but020.empty:
                self._ensure_tables_for_rule(['BUT020'], rule_code)
                but020 = self._get_but020_table_for_join()
            if but020 is None or but020.empty:
                print(f'      [WARN] Таблица BUT020 не найдена или пуста для {rule_code}')
                return df
            addr_but, partner_but = self._resolve_but020_join_columns(but020)
            if not addr_but or not partner_but:
                print(f'      [WARN] В BUT020 не найдены Addr. No. и Business Partner для {rule_code} (колонки: {list(but020.columns)[:10]})')
                return df
            df = df.copy()
            df['_ak'] = _norm_key(df[addr_col])
            but_join = but020[[addr_but, partner_but]].copy()
            but_join['_ak'] = _norm_key(but_join[addr_but])
            but_join = but_join.drop_duplicates(subset=['_ak'], keep='first')
            df = df.merge(but_join[['_ak', partner_but]], on='_ak', how='left').drop(columns=['_ak'], errors='ignore')
            if partner_but != 'PARTNER' and partner_but in df.columns:
                df = df.rename(columns={partner_but: 'PARTNER'})
            partner_col = 'PARTNER'
            if partner_col not in df.columns:
                df = self._ensure_adr2_partner(df, rule_code)
            if 'PARTNER' not in df.columns:
                print(f'      [WARN] PARTNER не добавлен из BUT020 для {rule_code}')
                return df
            kna1 = self._get_table_for_rules('KNA1')
            if kna1 is None or kna1.empty:
                self._ensure_tables_for_rule(['KNA1'], rule_code)
                kna1 = self._get_table_for_rules('KNA1')
            if kna1 is None or kna1.empty:
                print(f'      [WARN] Таблица KNA1 не найдена или пуста для {rule_code}')
                return df
            kunnr_col = self._find_kunnr_column(kna1) or next((c for c in kna1.columns if str(c).upper() == 'KUNNR'), None)
            if not kunnr_col:
                kunnr_col = next((c for c in kna1.columns if str(c).upper() in ('CUSTOMER', 'CUSTOMER_CODE')), None)
            aufsd_col = next((c for c in kna1.columns if str(c).upper() == 'AUFSD'), None)
            if not aufsd_col:
                aufsd_col = next((c for c in kna1.columns if str(c).upper() in ('ORBLK', 'CENTRAL_ORDER_BLOCK_CODE')), None)
            if not aufsd_col:
                aufsd_col = self._find_column_alternative(kna1.columns, 'AUFSD', 'KNA1')
            if not kunnr_col or not aufsd_col:
                print(f'      [WARN] В KNA1 не найдены KUNNR или AUFSD для {rule_code}')
                return df
            partner_src = partner_col if partner_col in df.columns else partner_but
            df['_partner_key'] = _norm_key(df[partner_src])
            kna1_join = kna1[[kunnr_col, aufsd_col]].copy()
            kna1_join['_partner_key'] = _norm_key(kna1_join[kunnr_col])
            kna1_join = kna1_join.drop_duplicates(subset=['_partner_key'], keep='first')
            df = df.merge(kna1_join[['_partner_key', aufsd_col]].rename(columns={aufsd_col: 'AUFSD'}), on='_partner_key', how='left').drop(columns=['_partner_key'], errors='ignore')
            blocked_codes = {'E', 'G', 'SP', 'R', 'U'}
            if str(rule_code or '').strip().upper() in self.ADR2_PHONE_EMPTY_PERS_RULES:
                blocked_codes.add('S')
            aufsd_raw = df['AUFSD']
            aufsd_raw = aufsd_raw.where(aufsd_raw.notna(), '')
            aufsd_norm = aufsd_raw.astype(str).str.strip().str.upper()
            is_blocked = aufsd_norm.isin(blocked_codes)
            before = len(df)
            out = df.loc[~is_blocked].copy()
            dropped = before - len(out)
            if dropped > 0:
                print(f'      [FILTER] {rule_code}: исключены заблокированные KNA1.AUFSD in {sorted(blocked_codes)}: {dropped:,} (осталось {len(out):,})')
            return out
        except Exception as e:
            print(f'      [WARN] Ошибка _filter_adr2_rccomp_375_1_scope_by_kna1_aufsd для {rule_code}: {e}')
            return df

    def _filter_adr2_by_knvv_aufsd_fm(self, df, rule_code, table_name=None):
        if table_name and str(table_name).strip().upper() != 'ADR2':
            return df
        try:

            def _norm_key(series: pd.Series) -> pd.Series:
                s = series.astype(str).str.strip()
                s = s.str.replace('\\.0$', '', regex=True)
                s = s.str.replace('\\D+', '', regex=True)
                return s.str.zfill(10)
            addr_col = self._resolve_addrnumber_column(df, 'ADR2')
            if not addr_col:
                print(f'      [FILTER] Колонка ADDRNUMBER не найдена в ADR2 для {rule_code}')
                return df
            but020 = self._get_but020_table_for_join()
            if but020 is None or but020.empty:
                print(f'      [WARN] Таблица BUT020 не найдена или пуста для {rule_code}')
                return df
            addr_but, partner_but = self._resolve_but020_join_columns(but020)
            if not addr_but or not partner_but:
                print(f'      [WARN] В BUT020 не найдены Addr. No. и Business Partner для {rule_code} (колонки: {list(but020.columns)[:10]})')
                return df
            df = df.copy()
            df['_ak'] = _norm_key(df[addr_col])
            but_join = but020[[addr_but, partner_but]].copy()
            but_join['_ak'] = _norm_key(but_join[addr_but])
            but_join = but_join.drop_duplicates(subset=['_ak'], keep='first')
            df = df.merge(but_join[['_ak', partner_but]], on='_ak', how='left')
            df = df.drop(columns=['_ak'], errors='ignore')
            partner_col = 'PARTNER' if partner_but != 'PARTNER' and partner_but in df.columns else partner_but
            if partner_but != 'PARTNER' and partner_but in df.columns:
                df = df.rename(columns={partner_but: 'PARTNER'})
                partner_col = 'PARTNER'
            if partner_col not in df.columns:
                print(f'      [WARN] PARTNER не добавлен из BUT020 для {rule_code}')
                return df
            knvv = self.memory_manager.get_table('KNVV')
            if knvv is None or knvv.empty:
                if getattr(self, 'db_path', None):
                    import sqlite3
                    conn = connect_sqlite(self.db_path)
                    tables = pd.read_sql_query("SELECT name FROM sqlite_master WHERE type='table'", conn)
                    knvv_name = next((r[0] for r in tables.values if str(r[0]).strip().upper() == 'KNVV'), None)
                    if knvv_name:
                        knvv = pd.read_sql_query(f'SELECT * FROM "{knvv_name}"', conn)
                    conn.close()
            if knvv is None or knvv.empty:
                print(f'      [WARN] Таблица KNVV не найдена или пуста для {rule_code}')
                return df
            kunnr_knvv = next((c for c in knvv.columns if str(c).upper() in ('KUNNR', 'KUNNR_KNVV')), None)
            aufsd_knvv = next((c for c in knvv.columns if 'AUFSD' in str(c).upper()), None)
            if not kunnr_knvv or not aufsd_knvv:
                print(f'      [WARN] В KNVV не найдены KUNNR или AUFSD для {rule_code}')
                return df
            knvv_fm = knvv[knvv[aufsd_knvv].astype(str).str.strip().str.upper().isin(('F', 'M'))][[kunnr_knvv, aufsd_knvv]].drop_duplicates(subset=[kunnr_knvv], keep='first')
            knvv_fm = knvv_fm.rename(columns={kunnr_knvv: '_partner', aufsd_knvv: 'AUFSD'})
            df['_partner'] = _norm_key(df[partner_col])
            knvv_fm['_partner'] = _norm_key(knvv_fm['_partner'])
            before = len(df)
            df = df.merge(knvv_fm, on='_partner', how='inner')
            df = df.drop(columns=['_partner'], errors='ignore')
            print(f'      [FILTER] Фильтр ADR2 по KNVV AUFSD in (F,M): {len(df):,} из {before:,} строк для {rule_code}')
            if df.empty:
                print(f'      [WARN] После фильтра по блокам F/M данных нет для {rule_code}')
            return df
        except Exception as e:
            print(f'      [WARN] Ошибка _filter_adr2_by_knvv_aufsd_fm для {rule_code}: {e}')
            import traceback
            traceback.print_exc()
            return df

    def _non_empty_key_count(self, series) -> int:
        if series is None:
            return 0
        filled, _distinct = self._kunnr_join_key_stats(series)
        return filled

    def _kunnr_join_key_stats(self, series) -> tuple:
        if series is None:
            return (0, 0)
        try:
            norms = series.apply(self._norm_customer_partner_key)
        except Exception:
            return (0, 0)
        mask = norms.ne('')
        filled = int(mask.sum())
        distinct = int(norms[mask].nunique()) if filled else 0
        return (filled, distinct)

    def _is_adrc_table(self, table_name) -> bool:
        tn = str(table_name or '').strip().upper()
        if tn in self.ADRC_TABLE_ALIASES:
            return True
        norm = tn.replace('/', '').replace(' ', '').replace('_', '')
        return norm in ('LOTGCADR', 'DMCUSTOMERADDRESS')

    def _is_lot_gc_adr_table(self, table_name) -> bool:
        tn = str(table_name or '').strip().upper()
        if tn in self.LOT_GC_ADR_TABLE_ALIASES:
            return True
        norm = tn.replace('/', '').replace(' ', '').replace('_', '')
        return norm == 'LOTGCADR'

    def _is_blocked_kna1_join_column(self, col_name) -> bool:
        if col_name is None:
            return True
        cu = str(col_name).strip().upper().replace(' ', '').replace('_', '')
        if cu in self.KNA1_JOIN_BLOCKED_COLUMNS:
            return True
        if cu in ('CLIENT', 'MANDT', 'MANDANT') or cu.endswith('CLIENT'):
            return True
        return False

    def _pick_best_kunnr_column(self, df, table_name: str='KNB1'):
        if df is None or df.empty:
            return None
        tn = str(table_name or '').strip().upper()
        col_upper = {str(c).strip().upper(): c for c in df.columns}
        if tn == 'KNB1':
            name_order = ('CUSTOMER', 'KUNNR', 'CUSTOMER_CODE', 'KUNNR_KNB1')
        elif tn == 'KNA1':
            name_order = ('KUNNR', 'CUSTOMER', 'CUSTOMER_CODE', 'KUNNR_KNB1')
        elif tn in self.KNA1_JOIN_VIA_BUT020_TABLES or self._is_lot_gc_adr_table(table_name):
            name_order = ('PARTNER', 'CUSTOMER', 'KUNNR', 'CUSTOMER_CODE')
        else:
            name_order = ('CUSTOMER', 'KUNNR', 'CUSTOMER_CODE', 'PARTNER')
        priority = {name: i for i, name in enumerate(name_order)}
        candidates = []
        for name in name_order:
            if name in col_upper:
                candidates.append(col_upper[name])
        if not candidates:
            try:
                from utils.column_map_resolver import resolve_column_in_df
                for sap in ('KUNNR', 'Customer', 'PARTNER'):
                    c = resolve_column_in_df(df, sap, table_name, self.column_map, parent_dir)
                    if c and c not in candidates:
                        candidates.append(c)
            except ImportError:
                pass
        if not candidates:
            found = self._find_kunnr_column(df)
            if found and not self._is_blocked_kna1_join_column(found):
                return found
            return None
        candidates = [c for c in candidates if not self._is_blocked_kna1_join_column(c)]
        if not candidates:
            if tn in self.KNA1_JOIN_VIA_BUT020_TABLES:
                print(f'      [WARN] {table_name}: нет ключа клиента (PARTNER/KUNNR); CLIENT/MANDT не используется для JOIN с KNA1')
            return None

        def _score(col):
            filled, distinct = self._kunnr_join_key_stats(df[col])
            prio = priority.get(str(col).strip().upper(), len(name_order))
            return (filled, distinct, -prio)
        best = max(candidates, key=_score)
        filled_b, distinct_b = self._kunnr_join_key_stats(df[best])
        if filled_b == 0:
            print(f'      [WARN] {table_name}: все кандидаты ключа клиента пусты ({candidates})')
        elif len(candidates) > 1:
            alt = [c for c in candidates if c != best]
            if alt:
                c0 = alt[0]
                f0, d0 = self._kunnr_join_key_stats(df[c0])
                if f0 == filled_b and d0 != distinct_b and (d0 < max(100, distinct_b // 100)):
                    print(f'      [JOIN] {table_name}: ключ KUNNR/Customer [{best}] (заполнено {filled_b:,}, уникальных {distinct_b:,}); отклонён [{c0}] (уникальных {d0:,})')
        return best

    def _resolve_knb1_kna1_join_column(self, df, table_name: str):
        return self._pick_best_kunnr_column(df, table_name)

    def _join_kna1_ktokd_rconf_24_1_adrc(self, df, table_name='ADRC', rule_code='RCCONF_24.1'):
        """RCCONF_24.1: только ADRC.AddrNo -> BUT020.Business Partner -> KNA1.KTOKD; CLIENT/mandant запрещён."""
        if df is None or df.empty:
            return df
        if self._find_account_group_column(df):
            print(f'      [CACHE] {rule_code}: account_group_code уже есть — ADRC→BUT020→KNA1 skip')
            return df
        print(f'      [JOIN] [{self.CHECKER_BUILD_ID}] RCCONF_24.1: ADRC.[Addr. No.] -> BUT020.[Business Partner] -> KNA1.[KTOKD/Group_1]')
        out = self._drop_kna1_account_group_columns(df)
        out, join_col = self._merge_adrc_partner_from_but020(out, table_name or 'ADRC', rule_code)
        if not join_col or join_col not in out.columns:
            print('      [WARN] RCCONF_24.1: не удалось получить Business Partner через BUT020')
            return out
        if self._is_blocked_kna1_join_column(join_col):
            print(f'      [ERROR] RCCONF_24.1: колонка {join_col} не может использоваться для JOIN с KNA1')
            return out
        partner_filled = self._non_empty_key_count(out[join_col])
        if partner_filled == 0:
            print(f'      [WARN] RCCONF_24.1: PARTNER пустой после ADRC->BUT020 (колонка {join_col})')
            return out
        if self._get_table_for_rules('KNA1') is None or self._get_table_for_rules('KNA1').empty:
            print('      [INFO] KNA1 отсутствует в RAM для RCCONF_24.1 — загружаем...')
            try:
                self.memory_manager.load_selected_tables_to_ram(['KNA1'], add_reference_tables=False)
                setattr(self, '_kna1_ktokd_lookup_df', None)
            except Exception as e:
                print(f'      [WARN] Не удалось загрузить KNA1: {e}')
        return self._merge_kna1_account_group_from_lookup(out, table_name or 'ADRC', rule_code, join_col)

    def _add_account_group_code_from_kna1(self, df, table_name, rule_code):
        try:
            rule_code_u = str(rule_code).strip().upper()
            table_u = str(table_name or '').strip().upper()
            if rule_code_u == 'RCCONF_24.1' and self._is_adrc_table(table_name):
                return self._join_kna1_ktokd_rconf_24_1_adrc(df, table_name, rule_code)
            if rule_code_u in self.RULES_LOT_GC_ADR_BUT020 and self._is_lot_gc_adr_table(table_name):
                return self._join_kna1_ktokd_lot_gc_adr_via_but020(df, table_name, rule_code)
            force_rebuild_for_rule = table_u == 'KNB1' or rule_code_u in getattr(self, 'RULES_FORCE_KNA1_KTOKD_JOIN', ('RCCONF_24.1', 'RCCONF_115.11'))
            if str(rule_code).strip().upper() == 'RCCONF_113.1':
                print('      [DEBUG] RCCONF_113.1 JOIN PATH v2 (memory->sqlite fallback)')

            def _norm_join_key(v):
                return self._norm_customer_partner_key(v)
            if not force_rebuild_for_rule and ('account_group_code' in df.columns or 'KTOKD' in df.columns):
                print(f'      [JOIN] account_group_code уже присутствует в таблице {table_name}')
                return df
            if force_rebuild_for_rule:
                df = self._drop_kna1_account_group_columns(df)
            print(f'      [JOIN] Добавление account_group_code из KNA1 для правила {rule_code} в таблице {table_name}...')
            join_col = None
            is_rule_24_1 = rule_code_u == 'RCCONF_24.1'
            if table_u == 'KNB1':
                join_col = self._resolve_knb1_kna1_join_column(df, table_name)
                if join_col:
                    print(f'      [JOIN] KNB1: ключ {table_name}.{join_col} (Customer/KUNNR) -> KNA1.Customer/KUNNR -> KNA1.KTOKD (Group_1) как account_group_code')
            if is_rule_24_1 and self._is_adrc_table(table_name):
                print(f'      [JOIN] [{self.CHECKER_BUILD_ID}] RCCONF_24.1 fallback: ADRC→BUT020→KNA1')
                df, join_col = self._merge_adrc_partner_from_but020(df, table_name, rule_code)
                if join_col:
                    print(f'      [JOIN] RCCONF_24.1: шаг 2 — Business Partner из BUT020 -> KNA1.Customer (колонка в ADRC: {join_col})')
                else:
                    print(f'      [WARN] RCCONF_24.1: не удалось получить PARTNER через ADRC->BUT020; JOIN с KNA1 пропущен')
                    return df
            elif is_rule_24_1:
                partner_direct = next((c for c in df.columns if str(c).strip().upper() == 'PARTNER'), None)
                if partner_direct and self._non_empty_key_count(df[partner_direct]) > 0:
                    join_col = partner_direct
                    print(f'      [JOIN] RCCONF_24.1: принудительный JOIN по PARTNER -> KNA1.KUNNR (колонка: {join_col})')
            if not join_col and not (is_rule_24_1 and self._is_adrc_table(table_name)):
                join_col = self._resolve_knb1_kna1_join_column(df, table_name)
                if join_col and self._is_blocked_kna1_join_column(join_col):
                    print(f'      [WARN] {table_name}: колонка {join_col} не подходит для JOIN с KNA1 (mandant/CLIENT)')
                    join_col = None
                elif join_col:
                    if is_rule_24_1 and self._is_blocked_kna1_join_column(join_col):
                        print(f'      [ERROR] [{self.CHECKER_BUILD_ID}] RCCONF_24.1: отклонён JOIN по [{join_col}] — нужен ADRC→BUT020→KNA1')
                        join_col = None
                    else:
                        print(f'      [JOIN] Найдена колонка для JOIN в {table_name}: {join_col}')
            if not join_col and not (is_rule_24_1 and self._is_adrc_table(table_name)):
                for col in df.columns:
                    col_lower = col.lower()
                    if col_lower in ['kunnr', 'customer_code', 'customer', 'kunnr_knvv', 'kunnr_knb1']:
                        if not self._is_blocked_kna1_join_column(col):
                            join_col = col
                            print(f'      [JOIN] Найдена колонка для JOIN в {table_name}: {col}')
                            break
            join_mode = 'kunnr'
            if not join_col and str(table_name or '').strip().upper() == 'ADRC':
                df, join_col = self._merge_adrc_partner_from_but020(df, table_name, rule_code)
                if join_col and is_rule_24_1:
                    print(f'      [JOIN] RCCONF_24.1: путь JOIN по PARTNER (ADRC -> BUT020 -> KNA1.KUNNR)')
                elif join_col:
                    print(f'      [JOIN] ADRC: путь JOIN по PARTNER (ADRC -> BUT020 -> KNA1.KUNNR)')
            if not join_col:
                print(f'      [WARN] Колонка для JOIN (KUNNR/customer_code или ADRC address) не найдена в {table_name} для правила {rule_code}')
                return df
            if self._get_table_for_rules('KNA1') is None or self._get_table_for_rules('KNA1').empty:
                print(f'      [INFO] KNA1 отсутствует в RAM для {rule_code} — загружаем...')
                try:
                    self.memory_manager.load_selected_tables_to_ram(['KNA1'], add_reference_tables=False)
                    setattr(self, '_kna1_ktokd_lookup_df', None)
                except Exception as e:
                    print(f'      [WARN] Не удалось загрузить KNA1: {e}')
            return self._merge_kna1_account_group_from_lookup(df, table_name, rule_code, join_col)
        except Exception as e:
            print(f'      [WARN] Ошибка при добавлении account_group_code из KNA1 для правила {rule_code}: {e}')
            import traceback
            traceback.print_exc()
            return df

    def _find_kna1_ktokd_column_in_df(self, df):
        if df is None or df.empty:
            return None
        col_lower = {str(c).strip().lower(): c for c in df.columns}
        for name in ('ktokd', 'kna.ktokd', 'account_group_code', 'b.account_group_code', 'b.ktokd', 'group_1', 'lookup_account_group_ktokd'):
            if name in col_lower:
                return col_lower[name]
        return None

    def _place_column_after(self, df, col_name, after_col_names):
        if df is None or col_name not in df.columns:
            return df
        after_col = None
        upper_map = {str(c).strip().upper(): c for c in df.columns}
        for name in after_col_names:
            if name.upper() in upper_map:
                after_col = upper_map[name.upper()]
                break
        if not after_col:
            return df
        cols = [c for c in df.columns if c != col_name]
        if after_col not in cols:
            return df
        ix = cols.index(after_col) + 1
        return df[cols[:ix] + [col_name] + cols[ix:]]

    def _normalize_rule_code(self, rule_code: str) -> str:
        return re.sub('[^A-Za-z0-9._-]', '', str(rule_code or '')).strip().upper()

    def _format_ktokd_for_export(self, series):
        if series is None:
            return pd.Series(dtype=object)
        s = series.astype(str).str.strip().str.replace('\\.0+$', '', regex=True)
        return s.replace({'nan': '', 'None': '', 'null': '', 'NaN': ''})

    def _find_customer_column_for_kna1_join(self, df, table_name: str='KNB1'):
        return self._pick_best_kunnr_column(df, table_name or 'KNB1')

    def _build_kna1_ktokd_lookup(self, force_reload: bool=False):
        cache_key = '_kna1_ktokd_lookup_df'
        if not force_reload and getattr(self, cache_key, None) is not None:
            return getattr(self, cache_key)
        kna1_df = None
        if hasattr(self, 'memory_manager'):
            kna1_df = self.memory_manager.get_table('KNA1')
        if kna1_df is None or kna1_df.empty:
            if getattr(self, 'db_path', None):
                try:
                    conn = connect_sqlite(self.db_path)
                    try:
                        kna1_df = pd.read_sql_query('SELECT "Customer", "Group_1" FROM "KNA1"', conn)
                    except Exception:
                        kna1_df = pd.read_sql_query('SELECT * FROM "KNA1"', conn)
                    conn.close()
                except Exception:
                    kna1_df = None
        lookup = pd.DataFrame(columns=['_join_key', 'KTOKD'])
        if kna1_df is None or kna1_df.empty:
            setattr(self, cache_key, lookup)
            return lookup
        kna1_mapped = self._apply_rule_time_column_map(kna1_df.copy(), 'KNA1')
        kunnr_col = self._pick_best_kunnr_column(kna1_mapped, 'KNA1')
        ktokd_col = None
        for c in kna1_mapped.columns:
            cl = str(c).strip().lower()
            if cl in ('group_1', 'ktokd', 'account_group_code'):
                if ktokd_col is None or self._non_empty_key_count(kna1_mapped[c]) > self._non_empty_key_count(kna1_mapped[ktokd_col]):
                    ktokd_col = c
        kna1_df = kna1_mapped
        if kunnr_col and ktokd_col:
            lookup = kna1_df[[kunnr_col, ktokd_col]].copy()
            lookup['_join_key'] = lookup[kunnr_col].apply(self._norm_customer_partner_key)
            lookup['KTOKD'] = self._format_ktokd_for_export(lookup[ktokd_col])
            lookup = lookup.drop_duplicates(subset=['_join_key'], keep='first')[['_join_key', 'KTOKD']]
        if kunnr_col and ktokd_col:
            _kf, _kd = self._kunnr_join_key_stats(kna1_df[kunnr_col])
            print(f'      [JOIN] справочник KNA1: ключ [{kunnr_col}] ({_kf:,} ключей, уникальных {_kd:,}), KTOKD из [{ktokd_col}]')
        setattr(self, cache_key, lookup)
        return lookup

    def _drop_kna1_account_group_columns(self, df):
        if df is None or df.empty:
            return df
        drop = []
        for c in df.columns:
            cl = str(c).strip().lower()
            cu = str(c).strip().upper()
            if cl in ('account_group_code', 'b.account_group_code', 'ktokd', 'b.ktokd', 'kna.ktokd', 'group_1') or cu == 'KTOKD':
                drop.append(c)
        if drop:
            return df.drop(columns=drop, errors='ignore')
        return df

    def _merge_kna1_account_group_from_lookup(self, df, table_name, rule_code, join_col):
        if df is None or df.empty or (not join_col):
            return df
        if self._find_account_group_column(df):
            print(f'      [CACHE] {rule_code}: account_group_code уже есть — KNA1 KTOKD merge skip')
            return df
        if self._is_blocked_kna1_join_column(join_col):
            rule_u = str(rule_code or '').strip().upper()
            if rule_u == 'RCCONF_24.1' and self._is_adrc_table(table_name):
                print(f'      [RECOVER] [{self.CHECKER_BUILD_ID}] RCCONF_24.1: CLIENT/mandant заблокирован — переключаемся на ADRC→BUT020→KNA1')
                return self._join_kna1_ktokd_rconf_24_1_adrc(df, table_name, rule_code)
            print(f'      [ERROR] {rule_code}: JOIN с KNA1 по [{join_col}] запрещён (mandant/CLIENT). Сборка: {self.CHECKER_BUILD_ID}. Для ADRC: ADRC→BUT020→Business Partner.')
            return df
        lookup = self._build_kna1_ktokd_lookup(force_reload=False)
        if lookup is None or lookup.empty:
            print(f'      [WARN] {rule_code}: справочник KNA1 (Customer->Group_1) пуст')
            return df
        out = self._drop_kna1_account_group_columns(df.copy())
        out['_join_key'] = out[join_col].apply(self._norm_customer_partner_key)
        matched_keys = out['_join_key'].isin(lookup['_join_key'])
        out = out.merge(lookup, on='_join_key', how='left')
        out = out.drop(columns=['_join_key'], errors='ignore')
        if 'KTOKD' in out.columns:
            out['account_group_code'] = out['KTOKD']
            out['b.account_group_code'] = out['KTOKD']
            out['ktokd'] = out['KTOKD']
            out['b.ktokd'] = out['KTOKD']
            out['kna.ktokd'] = out['KTOKD']
        from utils.sap_account_keys import norm_sap_account_group
        ktokd_norm = out['KTOKD'].apply(norm_sap_account_group) if 'KTOKD' in out.columns else pd.Series(dtype=str)
        filled = int((ktokd_norm != '').sum())
        n9038 = int((ktokd_norm == '9038').sum())
        self._last_kna1_join_stats = {'rows_after_join': len(out), 'filled_ktokd': filled, 'n9038': n9038, 'join_col': join_col, 'key_matched': int(matched_keys.sum())}
        rule_u = str(rule_code or '').strip().upper()
        if rule_u == 'RCCONF_24.1' and self._is_adrc_table(table_name):
            print(f'      [JOIN] [{self.CHECKER_BUILD_ID}] {rule_code}: Business Partner [{join_col}] = KNA1.Customer -> KTOKD: ключ совпал {int(matched_keys.sum()):,}/{len(out):,}, KTOKD заполнен: {filled:,}, из них 9038: {n9038:,}')
        else:
            print(f'      [JOIN] {rule_code}: KNA1.Group_1 -> {table_name} по [{join_col}]: ключ совпал {int(matched_keys.sum()):,}/{len(out):,}, KTOKD из KNA1: {filled:,}, из них 9038: {n9038:,}')
        if int(matched_keys.sum()) == 0 and filled > 0:
            print(f'      [WARN] {rule_code}: KTOKD не пустой, но ключей KNA1=0 — проверьте колонку JOIN (нужна Customer, не пустая KUNNR)')
        return out

    def _attach_kna1_ktokd_export_columns(self, df, rule_code=None):
        if df is None or df.empty:
            return df
        ag_col = self._find_account_group_column(df)
        out = df.copy()
        if ag_col is not None:
            out['KTOKD'] = self._format_ktokd_for_export(out[ag_col])
        else:
            customer_col = self._find_customer_column_for_kna1_join(out, 'KNB1')
            if customer_col:
                lookup = self._build_kna1_ktokd_lookup()
                if not lookup.empty:
                    out['_jk'] = out[customer_col].apply(self._norm_customer_partner_key)
                    out = out.merge(lookup, left_on='_jk', right_on='_join_key', how='left')
                    out = out.drop(columns=['_jk', '_join_key'], errors='ignore')
        if 'KTOKD' not in out.columns:
            out['KTOKD'] = ''
        out['KTOKD_SOURCE'] = 'KNA1'
        rule_u = self._normalize_rule_code(rule_code)
        if rule_u in self.RULES_KTOKD_ONLY_9038_SCOPE:
            out['RULE_SCOPE'] = 'only KNA1.KTOKD=9038'
        return self._place_column_after(out, 'KTOKD', ('Customer', 'KUNNR', 'CUSTOMER', 'Cl_', 'CLIENT'))

    def _enrich_error_df_kna1_ktokd(self, error_df, table_name, rule_code=None):
        if error_df is None or error_df.empty:
            return error_df
        rule_u = self._normalize_rule_code(rule_code)
        if 'KTOKD' in error_df.columns:
            out = error_df.copy()
            if 'KTOKD_SOURCE' not in out.columns:
                out['KTOKD_SOURCE'] = 'KNA1'
            if rule_u in self.RULES_KTOKD_ONLY_9038_SCOPE and 'RULE_SCOPE' not in out.columns:
                out['RULE_SCOPE'] = 'only KNA1.KTOKD=9038'
            return self._place_column_after(out, 'KTOKD', ('Customer', 'KUNNR', 'CUSTOMER', 'Cl_', 'CLIENT'))
        customer_col = self._find_customer_column_for_kna1_join(error_df, table_name or 'KNB1')
        if not customer_col:
            print(f'      [WARN] {rule_code}: в error_df нет Customer/KUNNR — колонки: {list(error_df.columns)[:12]}...')
            out = error_df.copy()
            out['KTOKD'] = ''
            out['KTOKD_SOURCE'] = 'KNA1 (join key not found)'
            return out
        try:
            lookup = self._build_kna1_ktokd_lookup()
            if lookup.empty:
                print(f'      [WARN] {rule_code}: справочник KNA1.KTOKD пуст — KTOKD не добавлен')
                out = error_df.copy()
                out['KTOKD'] = ''
                out['KTOKD_SOURCE'] = 'KNA1'
                return out
            out = error_df.copy()
            out['_join_key'] = out[customer_col].apply(self._norm_customer_partner_key)
            out = out.merge(lookup, on='_join_key', how='left')
            out = out.drop(columns=['_join_key'], errors='ignore')
            if 'KTOKD' not in out.columns:
                out['KTOKD'] = ''
            out['KTOKD_SOURCE'] = 'KNA1'
            filled = int((out['KTOKD'].astype(str).str.strip() != '').sum())
            print(f'      [JOIN] {rule_code}: KTOKD из KNA1 (Group_1) в error_df — заполнено {filled:,} из {len(out):,} (ключ: {customer_col})')
            if rule_u in self.RULES_KTOKD_ONLY_9038_SCOPE:
                out['RULE_SCOPE'] = 'only KNA1.KTOKD=9038'
                ktokd_chk = out['KTOKD'].astype(str).str.strip()
                not_9038 = ~ktokd_chk.isin({'9038', ''}) & ktokd_chk.notna()
                if not_9038.any():
                    print(f'      [WARN] {rule_code}: {int(not_9038.sum()):,} строк в error_df с KTOKD != 9038')
            out = self._place_column_after(out, 'KTOKD', ('Customer', 'KUNNR', 'CUSTOMER', 'Cl_', 'CLIENT'))
            if 'KTOKD_SOURCE' in out.columns:
                out = self._place_column_after(out, 'KTOKD_SOURCE', ('KTOKD',))
            if 'RULE_SCOPE' in out.columns:
                out = self._place_column_after(out, 'RULE_SCOPE', ('KTOKD', 'KTOKD_SOURCE'))
            return out
        except Exception as e:
            print(f'      [WARN] {rule_code}: не удалось подтянуть KTOKD из KNA1 в error_df: {e}')
            traceback.print_exc()
            out = error_df.copy()
            out['KTOKD'] = ''
            out['KTOKD_SOURCE'] = 'KNA1 (error)'
            return out

    def _add_central_order_block_code_from_kna1(self, df, table_name, rule_code):
        try:
            if df is None or df.empty:
                return df
            if 'central_order_block_code' in df.columns:
                return df

            def _norm_partner_key(v):
                if v is None or (isinstance(v, float) and pd.isna(v)):
                    return ''
                s = str(v).replace('\ufeff', '').replace('\xa0', '').strip()
                if re.fullmatch('\\d+\\.0+', s):
                    s = s.split('.')[0]
                digits = re.sub('\\D', '', s)
                if digits:
                    s = digits
                return s.lstrip('0') or '0'
            partner_col = next((c for c in df.columns if str(c).strip().upper() == 'PARTNER1'), None)
            if not partner_col:
                partner_col = next((c for c in df.columns if 'PARTNER1' in str(c).strip().upper()), None)
            if not partner_col:
                partner_col = next((c for c in df.columns if str(c).strip().upper() == 'PARTNER2'), None)
            if not partner_col:
                partner_col = next((c for c in df.columns if 'PARTNER2' in str(c).strip().upper()), None)
            if not partner_col:
                print(f'      [WARN] {rule_code}: в {table_name} не найдены колонки PARTNER1/PARTNER2 для JOIN с KNA1')
                return df
            kna1_df = self._get_table_for_rules('KNA1')
            if kna1_df is None or kna1_df.empty:
                try:
                    self.memory_manager.load_selected_tables_to_ram(['KNA1'], add_reference_tables=False)
                    kna1_df = self._get_table_for_rules('KNA1')
                except Exception:
                    kna1_df = None
            if kna1_df is None or kna1_df.empty:
                try:
                    conn = connect_sqlite(self.db_path)
                    try:
                        kna1_df = pd.read_sql_query('SELECT "KUNNR","AUFSD" FROM "KNA1"', conn)
                    except Exception:
                        kna1_df = pd.read_sql_query('SELECT * FROM "KNA1"', conn)
                    conn.close()
                except Exception as e:
                    print(f'      [WARN] {rule_code}: не удалось загрузить KNA1 для central_order_block_code: {e}')
                    return df
            if kna1_df is None or kna1_df.empty:
                print(f'      [WARN] {rule_code}: KNA1 пуста, central_order_block_code не добавлен')
                return df
            kna1_df = self._apply_rule_time_column_map(kna1_df, 'KNA1')
            try:
                from utils.column_map_resolver import resolve_column_in_df
                kna1_kunnr_col = resolve_column_in_df(kna1_df, 'KUNNR', 'KNA1', self.column_map, parent_dir)
                aufsd_col = resolve_column_in_df(kna1_df, 'AUFSD', 'KNA1', self.column_map, parent_dir) or resolve_column_in_df(kna1_df, 'central_order_block_code', 'KNA1', self.column_map, parent_dir)
            except ImportError:
                kna1_kunnr_col = None
                aufsd_col = None
            if not kna1_kunnr_col:
                kna1_kunnr_col = next((c for c in kna1_df.columns if str(c).strip().upper() == 'KUNNR'), None)
            if not aufsd_col:
                aufsd_col = next((c for c in kna1_df.columns if str(c).strip().upper() == 'AUFSD'), None)
            if not kna1_kunnr_col or not aufsd_col:
                print(f'      [WARN] {rule_code}: в KNA1 не найдены KUNNR/AUFSD для JOIN')
                return df
            out = df.copy()
            out['_partner2_key'] = out[partner_col].apply(_norm_partner_key)
            kna1_join = kna1_df[[kna1_kunnr_col, aufsd_col]].copy()
            kna1_join['_partner2_key'] = kna1_join[kna1_kunnr_col].apply(_norm_partner_key)
            kna1_join = kna1_join[['_partner2_key', aufsd_col]].drop_duplicates(subset=['_partner2_key'], keep='first').rename(columns={aufsd_col: 'central_order_block_code'})
            out = out.merge(kna1_join, on='_partner2_key', how='left')
            out = out.drop(columns=['_partner2_key'], errors='ignore')
            print(f'      [JOIN] {rule_code}: добавлен central_order_block_code из KNA1.AUFSD по {table_name}.{partner_col} -> KNA1.{kna1_kunnr_col}')
            return out
        except Exception as e:
            print(f'      [WARN] Ошибка добавления central_order_block_code из KNA1 для {rule_code}: {e}')
            return df
    def _log_empty_scope_success(self, rule, table_name, timestamp, comment=''):
        # После фильтров строк не осталось: статус Успешно, нули, не ПРОПУЩЕНО и не ошибка выполнения.
        self._last_rule_skip_reason = None
        self._thread_rule_state.skip_reason = None
        self._thread_rule_state.empty_scope_success = True
        if not self._should_save_current_rule():
            return
        rule_code = rule.get('rule_code', 'UNKNOWN')
        self._append_result({
            'rule_code': rule_code,
            'rule_description': rule.get('rule_description', 'Unknown rule'),
            'quality_category': rule.get('quality_category', 'Unknown'),
            'table_name': table_name,
            'column_checked': rule.get('column_name_checked', ''),
            'matched_column': '',
            'total_records': 0,
            'passed': 0,
            'failed': 0,
            'total_evaluated': 0,
            'success_rate_%': 0,
            'execution_time_sec': 0,
            'check_date': timestamp,
            'status': 'УСПЕШНО',
            'status_color': 'green',
            'error_file': 'Нет',
            'comments': comment or 'Строк для анализа после фильтров не оказалось.',
        })

    def _log_skipped_rule(self, rule, table_name, reason, timestamp):
        """Правило не вошло в оценку: в сводке нули и текст, почему оно пропущено."""
        self._last_rule_skip_reason = reason
        self._thread_rule_state.skip_reason = reason
        if not self._should_save_current_rule():
            return
        rule_code = rule.get('rule_code', 'UNKNOWN')
        self._append_result({'rule_code': rule_code, 'rule_description': rule.get('rule_description', 'Unknown rule'), 'quality_category': rule.get('quality_category', 'Unknown'), 'table_name': table_name, 'column_checked': rule.get('column_name_checked', ''), 'matched_column': '', 'total_records': 0, 'passed': 0, 'failed': 0, 'total_evaluated': 0, 'success_rate_%': 0, 'execution_time_sec': 0, 'check_date': timestamp, 'status': 'ПРОПУЩЕНО', 'status_color': 'gray', 'error_file': 'Нет', 'comments': f'Пропущено: {reason}'})

    def _log_failed_rule(self, rule, table_name, error_message, timestamp):
        rule_code = rule.get('rule_code', 'UNKNOWN')
        self._append_result({'rule_code': rule_code, 'rule_description': rule.get('rule_description', 'Unknown rule'), 'quality_category': rule.get('quality_category', 'Unknown'), 'table_name': table_name, 'column_checked': rule.get('column_name_checked', ''), 'matched_column': '', 'total_records': 0, 'passed': 0, 'failed': 0, 'total_evaluated': 0, 'success_rate_%': 0, 'execution_time_sec': 0, 'check_date': timestamp, 'status': 'ОШИБКА ВЫПОЛНЕНИЯ', 'status_color': 'dark_red', 'error_file': 'Нет', 'comments': f'Ошибка: {error_message}'})

    def _sync_results_error_files(self):
        saved = getattr(self, 'saved_error_files', {}) or {}
        for result in self.results:
            rule_code = str(result.get('rule_code', '') or '').strip()
            table_name = str(result.get('table_name', '') or '').strip()
            if not rule_code:
                continue
            key = f'{rule_code}_{table_name}'
            failed = int(result.get('failed') or result.get('error_count') or 0)
            path = saved.get(key, '')
            stored = self.rule_errors.get(key, {})
            is_truncated = bool(stored.get('is_truncated', False))
            saved_rows = int(stored.get('saved_error_count') or 0)
            if path and os.path.isfile(path):
                result['error_file'] = 'Есть'
                result['error_file_path'] = path
                if is_truncated and saved_rows > 0:
                    result['comments'] = f'[!] ВНИМАНИЕ: Всего ошибок {failed:,}, сохранено только первые {saved_rows:,}! Обратите внимание!'
                elif self._saves_all_errors(rule_code, table_name) and failed > self.MAX_ERRORS_TO_SAVE:
                    result['comments'] = str(result.get('comments') or '').replace(f'сохранено только первые {self.MAX_ERRORS_TO_SAVE:,}', '').strip()
                    if result['comments'].startswith('[!] ВНИМАНИЕ:') and 'сохранено только' in result['comments']:
                        result['comments'] = ''
            elif failed > 0:
                stored = self.rule_errors.get(key, {})
                has_df = stored.get('error_df') is not None and (not stored.get('error_df').empty)
                result['error_file'] = 'Нет (не сохранено)' if not has_df else 'Есть'
                result['error_file_path'] = ''
            else:
                result['error_file'] = 'Нет'
                result['error_file_path'] = ''

    @staticmethod
    def _checked_column_names(error_df):
        names = []
        if error_df is None or getattr(error_df, 'empty', True):
            return names
        for key in ('DQ_COLUMN_CHECKED', 'DQ_COLUMN_CHECKED_1', 'DQ_COLUMN_CHECKED_2'):
            if key not in error_df.columns:
                continue
            series = error_df[key].dropna().astype(str).str.strip()
            series = series[series.ne('') & ~series.str.startswith('[!]')]
            if series.empty:
                continue
            for part in str(series.iloc[0]).split(','):
                name = part.strip()
                if name and name in error_df.columns and name not in names:
                    names.append(name)
        return names

    @staticmethod
    def _highlight_checked_columns_in_error_xlsx(filepath, error_df):
        names = FastDataQualityChecker._checked_column_names(error_df)
        if not names:
            return
        from openpyxl import load_workbook
        wb = load_workbook(filepath)
        yellow = PatternFill(start_color='FFFF99', end_color='FFFF99', fill_type='solid')
        header_yellow = PatternFill(start_color='FFE599', end_color='FFE599', fill_type='solid')
        for ws in wb.worksheets:
            headers = [cell.value for cell in next(ws.iter_rows(min_row=1, max_row=1))]
            for name in names:
                if name not in headers:
                    continue
                col_idx = headers.index(name) + 1
                for row_idx in range(1, ws.max_row + 1):
                    cell = ws.cell(row=row_idx, column=col_idx)
                    cell.fill = header_yellow if row_idx == 1 else yellow
        wb.save(filepath)

    def _save_rule_errors(self, timestamp=None):
        if not self.rule_errors:
            print(f'\n[INFO] Нет ошибок для сохранения')
            progress = getattr(self, 'run_progress', None)
            if progress is not None:
                progress.update(1, 1, 'ошибок нет')
            return
        print(f'\n[INFO] Сохранение ошибок по правилам...')
        print(f'   Всего правил с ошибками в памяти: {len(self.rule_errors)}')
        errors_by_table = {}
        for key, error_data in self.rule_errors.items():
            table_name = error_data['table_name']
            if table_name not in errors_by_table:
                errors_by_table[table_name] = 0
            errors_by_table[table_name] += 1
        print(f'   Ошибок по таблицам: {errors_by_table}')
        if timestamp is None:
            timestamp = datetime.now().strftime('%Y-%m-%d_%H-%M-%S')
        self.last_file_timestamp = timestamp
        self.saved_error_files = {}
        errors_dir = os.path.join(self.output_dir, f'errors_{timestamp}')
        self.last_errors_dir = errors_dir
        os.makedirs(errors_dir, exist_ok=True)
        print(f'   [INFO] Создана папка для ошибок: {errors_dir}')
        for enrich_key in [k for k in self.rule_errors if self.rule_errors[k].get('rule_code') in self.ADR2_KNVV_EXPORT_ENRICH_RULES and str(self.rule_errors[k].get('table_name', '')).strip().upper() == 'ADR2']:
            ed = self.rule_errors[enrich_key]
            rc = ed.get('rule_code')
            raw = ed.get('error_df')
            if raw is None or raw.empty:
                continue
            out = raw.copy()
            if rc == 'RCCONF_39.5':
                pcol = next((c for c in out.columns if 'PERSNUMBER' in str(c).upper() or ('PERSON' in str(c).upper() and 'NUMBER' in str(c).upper())), None)
                if pcol is not None:
                    v = out[pcol].astype(str).str.strip().str.upper()
                    empty = out[pcol].isna() | (v == '') | v.isin(['NONE', 'NAN', 'NULL', '-', '.'])
                    out = out.loc[empty].copy()
                    print(f'   [RCCONF_39.5] Оставлены только строки с пустым PERSNUMBER: {len(out):,} из {len(raw):,}')
                else:
                    print(f'   [RCCONF_39.5] Колонка PERSNUMBER не найдена. Имена колонок: {list(out.columns)}')
                from utils.ru_tel_format import is_valid_rccconf_39_5_value
                tcol = None
                if 'DQ_COLUMN_CHECKED' in out.columns:
                    try:
                        cn = out['DQ_COLUMN_CHECKED'].iloc[0]
                        if cn and str(cn).strip() in out.columns:
                            tcol = str(cn).strip()
                    except Exception:
                        pass
                if tcol is None:
                    tcol = next((c for c in out.columns if 'TEL' in str(c).upper() and ('NUMBER' in str(c).upper() or 'NR' in str(c).upper() or 'NUM' in str(c).upper())), None)
                if tcol is not None and (not out.empty):
                    drop = out[tcol].apply(lambda v: is_valid_rccconf_39_5_value(v, 'RCCONF_39.5'))
                else:
                    drop = pd.Series(False, index=out.index)
                    for c in out.columns:
                        if 'DQ_' in str(c):
                            continue
                        drop = drop | out[c].apply(lambda v: is_valid_rccconf_39_5_value(v, 'RCCONF_39.5'))
                if drop.any():
                    n_before = len(out)
                    out = out.loc[~drop].copy()
                    print(f'   [RCCONF_39.5] Убраны из выгрузки номера с валидным форматом: {n_before - len(out):,} строк')
            elif rc == 'RCCONF_39.5.2':
                from utils.ru_tel_format import is_valid_rccconf_39_5_value
                tcol = next((c for c in out.columns if 'TEL' in str(c).upper() and ('NUMBER' in str(c).upper() or 'NR' in str(c).upper() or 'NUM' in str(c).upper())), None)
                if tcol is not None and (not out.empty):
                    drop = out[tcol].apply(lambda v: is_valid_rccconf_39_5_value(v, 'RCCONF_39.5.2'))
                    if drop.any():
                        n_before = len(out)
                        out = out.loc[~drop].copy()
                        print(f'   [RCCONF_39.5.2] Убраны из выгрузки номера с валидным форматом: {n_before - len(out):,} строк')
            acol = next((c for c in out.columns if 'ADDRNUMBER' in str(c).upper()), None)
            if acol is not None and (not out.empty):
                try:
                    out = self._attach_partner_from_but020_by_addr(out, acol, log_prefix=f'   [{rc}] Добавлена колонка')
                except Exception as e:
                    print(f'   [{rc}] Ошибка при добавлении PARTNER: {e}')
            out = self._enrich_adr2_errors_with_knvv_so_dc_div(out, rc, log_prefix='   ')
            ed['error_df'] = out
            ed['saved_error_count'] = len(out)
            ed['total_error_count'] = ed.get('total_error_count') or ed.get('error_count') or len(out)
            ed['error_count'] = ed['total_error_count']
            ed['is_truncated'] = len(out) < int(ed['total_error_count'])
        saved_count = 0
        save_done = 0
        save_total = max(1, len(self.rule_errors))
        for key, error_data in self.rule_errors.items():
            try:
                rule_code = error_data['rule_code']
                table_name = error_data['table_name']
                error_df = error_data['error_df']
                if error_df is None or error_df.empty:
                    ec = int(error_data.get('error_count') or 0)
                    if ec > 0:
                        print(f'   [WARN] Пропускаем {key}: error_df пустой, но в отчёте {ec:,} ошибок — файл не создан')
                    else:
                        print(f'   [WARN] Пропускаем {key}: error_df пустой')
                    continue
                if str(table_name or '').strip().upper() == 'ADR2':
                    error_df = self._dedupe_adr2_by_partner(error_df, log_prefix=f'   [{rule_code}] ')
                    error_data['error_df'] = error_df
                if str(table_name or '').strip().upper() == 'ADRC':
                    name1_col = None
                    for c in error_df.columns:
                        if str(c).strip().upper() == 'NAME1':
                            name1_col = c
                            break
                    if name1_col is None:
                        name1_col = self._find_column_alternative(error_df.columns, 'NAME1', table_name)
                    if name1_col is None:
                        best_col, best_count = (None, 0)
                        for c in error_df.columns:
                            try:
                                cnt = (error_df[c].astype(str).str.strip().str.upper() == 'RESERVED').sum()
                                if cnt > best_count:
                                    best_count, best_col = (cnt, c)
                            except Exception:
                                pass
                        if best_col and best_count > 0:
                            name1_col = best_col
                    if name1_col and name1_col in error_df.columns:
                        val_str = error_df[name1_col].astype(str).str.strip().str.upper()
                        error_df = error_df[val_str != 'RESERVED'].copy()
                        if error_df.empty:
                            print(f'   [ADRC] {key}: после исключения NAME1=RESERVED записей не осталось, файл не создаётся')
                            continue
                is_adr2 = str(table_name or '').strip().upper() == 'ADR2'
                acol = next((c for c in error_df.columns if 'ADDRNUMBER' in str(c).upper()), None)
                if rule_code in ['RCCONF_38.5', 'RCCONF_39.3', 'RCCONF_39.3.2', 'RCCONF_39.5', 'RCCONF_39.5.2', 'RCCOMP_375.1.2'] and is_adr2 and (acol is not None):
                    try:
                        error_df = self._attach_partner_from_but020_by_addr(error_df, acol, log_prefix=f'   [INFO] {rule_code}: добавлена колонка')
                    except Exception as e:
                        print(f'   [ERROR] {rule_code}: ошибка при добавлении PARTNER: {e}')
                if is_adr2:
                    if rule_code in self.ADR2_KNVV_EXPORT_ENRICH_RULES:
                        if 'DChl' not in error_df.columns or 'KTOKD' not in error_df.columns:
                            error_df = self._enrich_adr2_errors_with_knvv_so_dc_div(error_df, rule_code, log_prefix='   ')
                    else:
                        need_aufsd = 'AUFSD' not in error_df.columns or error_df['AUFSD'].isna().all()
                        if need_aufsd:
                            partner_col = next((c for c in error_df.columns if str(c).upper() == 'PARTNER'), None)
                            if partner_col is None and acol is not None:
                                try:
                                    error_df = self._attach_partner_from_but020_by_addr(error_df, acol)
                                    partner_col = next((c for c in error_df.columns if str(c).upper() == 'PARTNER'), None)
                                except Exception as e:
                                    print(f'   [WARN] {rule_code}: не удалось подтянуть PARTNER для AUFSD: {e}')
                            if partner_col is None:
                                error_df['AUFSD'] = None
                                print(f'   [WARN] {rule_code}: колонка PARTNER не найдена, AUFSD пустая')
                            else:
                                try:
                                    knvv_df = self.memory_manager.get_table('KNVV')
                                    if (knvv_df is None or knvv_df.empty) and getattr(self, 'db_path', None):
                                        import sqlite3
                                        conn = connect_sqlite(self.db_path)
                                        tables = pd.read_sql_query("SELECT name FROM sqlite_master WHERE type='table'", conn)
                                        knvv_name = next((r[0] for r in tables.values if str(r[0]).strip().upper() == 'KNVV'), None)
                                        if knvv_name:
                                            knvv_df = pd.read_sql_query(f'SELECT * FROM "{knvv_name}"', conn)
                                        conn.close()
                                    if knvv_df is not None and (not knvv_df.empty):
                                        kunnr_col = next((c for c in knvv_df.columns if str(c).upper() in ('KUNNR', 'KUNNR_KNVV')), None)
                                        aufsd_knvv = next((c for c in knvv_df.columns if 'AUFSD' in str(c).upper()), None)
                                        if kunnr_col and aufsd_knvv:
                                            knvv_aufsd = knvv_df[[kunnr_col, aufsd_knvv]].drop_duplicates(subset=[kunnr_col], keep='first')
                                            knvv_aufsd = knvv_aufsd.rename(columns={kunnr_col: '_partner', aufsd_knvv: 'AUFSD'})
                                            knvv_aufsd['_partner'] = knvv_aufsd['_partner'].astype(str).str.strip()
                                            error_df = error_df.drop(columns=['AUFSD'], errors='ignore')
                                            error_df['_partner'] = error_df[partner_col].astype(str).str.strip()
                                            error_df = error_df.merge(knvv_aufsd[['_partner', 'AUFSD']], on='_partner', how='left')
                                            error_df = error_df.drop(columns=['_partner'], errors='ignore')
                                            print(f'   [INFO] {rule_code}: добавлена колонка AUFSD из KNVV для ADR2')
                                        else:
                                            error_df['AUFSD'] = None
                                            print(f'   [WARN] {rule_code}: в KNVV не найдены колонки KUNNR или AUFSD. Колонки: {list(knvv_df.columns)[:20]}')
                                    else:
                                        error_df['AUFSD'] = None
                                        if getattr(self, 'db_path', None):
                                            import sqlite3
                                            conn = connect_sqlite(self.db_path)
                                            tables = pd.read_sql_query("SELECT name FROM sqlite_master WHERE type='table'", conn)
                                            knvv_in_db = any((str(r[0]).strip().upper() == 'KNVV' for r in tables.values))
                                            conn.close()
                                            if not knvv_in_db:
                                                print(f'   [WARN] {rule_code}: таблица KNVV не найдена в БД (проверьте имя таблицы), колонка AUFSD пустая')
                                            else:
                                                print(f'   [WARN] {rule_code}: таблица KNVV в БД есть, но пуста (0 строк) или не загрузилась, колонка AUFSD пустая')
                                        else:
                                            print(f'   [WARN] {rule_code}: таблица KNVV не найдена, колонка AUFSD пустая')
                                except Exception as e:
                                    print(f'   [WARN] {rule_code}: ошибка при добавлении AUFSD: {e}')
                                    error_df['AUFSD'] = None
                is_ausp_table = str(table_name or '').strip().upper() in ('AUSP_143', 'AUSP_601', 'AUSP_148', 'AUSP_151')
                if is_ausp_table:
                    need_aufsd_ausp = 'AUFSD' not in error_df.columns or error_df['AUFSD'].isna().all()
                    if need_aufsd_ausp:
                        partner_guid_col = next((c for c in error_df.columns if 'PARTNER_GUID' in str(c).upper() or str(c).upper() == 'PARTNERGUID'), None)
                        if partner_guid_col is None:
                            error_df['AUFSD'] = None
                            print(f'   [WARN] {rule_code} ({table_name}): колонка PARTNER_GUID не найдена в ошибках, AUFSD пустая')
                        else:
                            try:
                                import sqlite3
                                conn = connect_sqlite(self.db_path)
                                tables_list = pd.read_sql_query("SELECT name FROM sqlite_master WHERE type='table'", conn)
                                but000_name = None
                                for _n in tables_list['name']:
                                    if str(_n).strip().upper() == 'BUT000':
                                        but000_name = _n
                                        break
                                if but000_name is None:
                                    conn.close()
                                    error_df['AUFSD'] = None
                                    print(f'   [WARN] {rule_code}: таблица BUT000 не найдена, AUFSD пустая')
                                else:
                                    but000_cols = pd.read_sql_query(f'PRAGMA table_info("{but000_name}")', conn)
                                    col_list = [r[1] for r in but000_cols.values]
                                    pg_but = next((c for c in col_list if 'PARTNER_GUID' in str(c).upper() or str(c).upper() == 'PARTNERGUID'), None)
                                    p_but = next((c for c in col_list if str(c).upper() == 'PARTNER'), None)
                                    if not pg_but or not p_but:
                                        conn.close()
                                        error_df['AUFSD'] = None
                                        print(f'   [WARN] {rule_code}: в BUT000 не найдены PARTNER_GUID или PARTNER')
                                    else:
                                        but000_df = pd.read_sql_query(f'SELECT "{pg_but}", "{p_but}" FROM "{but000_name}"', conn)
                                        but000_df = but000_df.rename(columns={pg_but: '_pg', p_but: '_partner'})
                                        but000_df = but000_df.drop_duplicates(subset=['_pg'], keep='first')
                                        conn.close()
                                        but000_df['_pg'] = but000_df['_pg'].astype(str).str.strip()
                                        error_df = error_df.merge(but000_df[['_pg', '_partner']], left_on=partner_guid_col, right_on='_pg', how='left')
                                        error_df = error_df.drop(columns=['_pg'], errors='ignore')
                                        if '_partner' not in error_df.columns:
                                            error_df['AUFSD'] = None
                                            print(f'   [WARN] {rule_code}: не удалось подтянуть PARTNER из BUT000')
                                        else:
                                            kna1_df = self._get_table_for_rules('KNA1')
                                            if kna1_df is None or kna1_df.empty:
                                                conn = connect_sqlite(self.db_path)
                                                kna1_tables = pd.read_sql_query("SELECT name FROM sqlite_master WHERE type='table'", conn)
                                                kna1_name = next((r[0] for r in kna1_tables.values if 'KNA1' in str(r[0]).upper()), None)
                                                if kna1_name:
                                                    kna1_df = pd.read_sql_query(f'SELECT * FROM "{kna1_name}"', conn)
                                                conn.close()
                                            if kna1_df is not None and (not kna1_df.empty):
                                                kunnr_col = next((c for c in kna1_df.columns if str(c).upper() == 'KUNNR'), None)
                                                aufsd_col = next((c for c in kna1_df.columns if 'AUFSD' in str(c).upper()), None)
                                                if kunnr_col and aufsd_col:
                                                    kna1_aufsd = kna1_df[[kunnr_col, aufsd_col]].drop_duplicates(subset=[kunnr_col], keep='first')
                                                    kna1_aufsd = kna1_aufsd.rename(columns={kunnr_col: '_kunnr', aufsd_col: 'AUFSD'})
                                                    kna1_aufsd['_kunnr'] = kna1_aufsd['_kunnr'].astype(str).str.strip()
                                                    error_df['_partner'] = error_df['_partner'].astype(str).str.strip()
                                                    error_df = error_df.drop(columns=['AUFSD'], errors='ignore')
                                                    error_df = error_df.merge(kna1_aufsd[['_kunnr', 'AUFSD']], left_on='_partner', right_on='_kunnr', how='left')
                                                    error_df = error_df.drop(columns=['_partner', '_kunnr'], errors='ignore')
                                                    print(f'   [INFO] {rule_code} ({table_name}): добавлена колонка AUFSD из KNA1 (AUSP.PARTNER_GUID -> BUT000 -> KNA1)')
                                                else:
                                                    error_df = error_df.drop(columns=['_partner'], errors='ignore')
                                                    error_df['AUFSD'] = None
                                                    print(f'   [WARN] {rule_code}: в KNA1 не найдены KUNNR или AUFSD')
                                            else:
                                                error_df = error_df.drop(columns=['_partner'], errors='ignore')
                                                error_df['AUFSD'] = None
                                                print(f'   [WARN] {rule_code}: таблица KNA1 не найдена, AUFSD пустая')
                            except Exception as e:
                                error_df['AUFSD'] = None
                                if '_partner' in error_df.columns:
                                    error_df = error_df.drop(columns=['_partner'], errors='ignore')
                                print(f'   [WARN] {rule_code}: ошибка при добавлении AUFSD для AUSP: {e}')
                    error_data['error_df'] = error_df
                if self._normalize_rule_code(rule_code) in self.RULES_ERROR_EXPORT_KNA1_KTOKD:
                    error_df = self._enrich_error_df_kna1_ktokd(error_df, table_name, rule_code)
                    error_data['error_df'] = error_df
                if not is_adr2 and (not is_ausp_table):
                    need_aufsd = 'AUFSD' not in error_df.columns or error_df['AUFSD'].isna().all()
                    if need_aufsd:
                        partner_col = next((c for c in error_df.columns if str(c).upper() == 'KUNNR'), None)
                        if partner_col is None:
                            partner_col = next((c for c in error_df.columns if str(c).upper() == 'PARTNER'), None)
                        acol_gen = next((c for c in error_df.columns if 'ADDRNUMBER' in str(c).upper()), None)
                        if partner_col is None and acol_gen is not None:
                            try:
                                error_df = self._attach_partner_from_but020_by_addr(error_df, acol_gen, log_prefix=f'   [INFO] {rule_code}: добавлена колонка')
                                partner_col = next((c for c in error_df.columns if str(c).upper() == 'PARTNER'), None)
                            except Exception as e:
                                print(f'   [WARN] {rule_code}: не удалось подтянуть PARTNER для AUFSD: {e}')
                        if partner_col is not None:
                            aufsd_added = False
                            try:
                                knvv_df = self.memory_manager.get_table('KNVV')
                                if (knvv_df is None or knvv_df.empty) and getattr(self, 'db_path', None):
                                    import sqlite3
                                    conn = connect_sqlite(self.db_path)
                                    tables = pd.read_sql_query("SELECT name FROM sqlite_master WHERE type='table'", conn)
                                    knvv_name = next((r[0] for r in tables.values if str(r[0]).strip().upper() == 'KNVV'), None)
                                    if knvv_name:
                                        knvv_df = pd.read_sql_query(f'SELECT * FROM "{knvv_name}"', conn)
                                    conn.close()
                                if knvv_df is not None and (not knvv_df.empty):
                                    kunnr_knvv = next((c for c in knvv_df.columns if str(c).upper() in ('KUNNR', 'KUNNR_KNVV')), None)
                                    aufsd_knvv = next((c for c in knvv_df.columns if 'AUFSD' in str(c).upper()), None)
                                    if kunnr_knvv and aufsd_knvv:
                                        knvv_aufsd = knvv_df[[kunnr_knvv, aufsd_knvv]].drop_duplicates(subset=[kunnr_knvv], keep='first')
                                        knvv_aufsd = knvv_aufsd.rename(columns={kunnr_knvv: '_partner', aufsd_knvv: 'AUFSD'})
                                        knvv_aufsd['_partner'] = knvv_aufsd['_partner'].astype(str).str.strip()
                                        error_df = error_df.drop(columns=['AUFSD'], errors='ignore')
                                        error_df['_partner'] = error_df[partner_col].astype(str).str.strip()
                                        error_df = error_df.merge(knvv_aufsd[['_partner', 'AUFSD']], on='_partner', how='left')
                                        error_df = error_df.drop(columns=['_partner'], errors='ignore')
                                        print(f'   [INFO] {rule_code} ({table_name}): добавлена колонка AUFSD из KNVV')
                                        aufsd_added = True
                                if not aufsd_added:
                                    kna1_df = self._get_table_for_rules('KNA1')
                                    if (kna1_df is None or kna1_df.empty) and getattr(self, 'db_path', None):
                                        import sqlite3
                                        conn = connect_sqlite(self.db_path)
                                        kna1_tables = pd.read_sql_query("SELECT name FROM sqlite_master WHERE type='table'", conn)
                                        kna1_name = next((r[0] for r in kna1_tables.values if 'KNA1' in str(r[0]).upper()), None)
                                        if kna1_name:
                                            kna1_df = pd.read_sql_query(f'SELECT * FROM "{kna1_name}"', conn)
                                        conn.close()
                                    if kna1_df is not None and (not kna1_df.empty):
                                        kunnr_col = next((c for c in kna1_df.columns if str(c).upper() == 'KUNNR'), None)
                                        aufsd_col = next((c for c in kna1_df.columns if 'AUFSD' in str(c).upper()), None)
                                        if kunnr_col and aufsd_col:
                                            kna1_aufsd = kna1_df[[kunnr_col, aufsd_col]].drop_duplicates(subset=[kunnr_col], keep='first')
                                            kna1_aufsd = kna1_aufsd.rename(columns={kunnr_col: '_partner', aufsd_col: 'AUFSD'})
                                            kna1_aufsd['_partner'] = kna1_aufsd['_partner'].astype(str).str.strip()
                                            error_df = error_df.drop(columns=['AUFSD'], errors='ignore')
                                            error_df['_partner'] = error_df[partner_col].astype(str).str.strip()
                                            error_df = error_df.merge(kna1_aufsd[['_partner', 'AUFSD']], on='_partner', how='left')
                                            error_df = error_df.drop(columns=['_partner'], errors='ignore')
                                            print(f'   [INFO] {rule_code} ({table_name}): добавлена колонка AUFSD из KNA1')
                                            aufsd_added = True
                                    if not aufsd_added:
                                        error_df['AUFSD'] = None
                            except Exception as e:
                                error_df['AUFSD'] = None
                                print(f'   [WARN] {rule_code} ({table_name}): ошибка при добавлении AUFSD: {e}')
                        else:
                            error_df['AUFSD'] = None
                total_errors = len(error_df)
                is_truncated = error_data.get('is_truncated', False)
                original_error_count = error_data.get('total_error_count') or error_data.get('error_count', total_errors)
                no_100k_limit = self._saves_all_errors(rule_code, table_name)
                limit_save = self._error_save_limit(rule_code, table_name)
                if limit_save is not None and total_errors > limit_save:
                    error_df = error_df.head(limit_save)
                    is_truncated = True
                    print(f'   [WARN] {rule_code} ({table_name}): ошибок {original_error_count:,}, в файл сохранено только {limit_save:,} (первые {limit_save:,})')
                elif no_100k_limit:
                    is_truncated = False
                    print(f'   [SAVE-ALL] {rule_code} ({table_name}): в файл уходят все {len(error_df):,} строк ошибок (лимит 100k отключён)')
                if is_adr2:
                    from utils.sap_date_format import format_dataframe_sap_date_columns
                    error_df = format_dataframe_sap_date_columns(error_df)
                    self._save_adr2_rule_errors_to_db(error_df, rule_code=rule_code, run_ts=timestamp)
                if is_truncated and len(error_df) > 0 and limit_save is not None:
                    warning_row = pd.DataFrame([{col: f'[!] ВНИМАНИЕ: Всего ошибок {original_error_count:,}, показано только первые {limit_save:,}' if col == error_df.columns[0] else '' for col in error_df.columns}])
                    error_df = pd.concat([warning_row, error_df], ignore_index=True)
                safe_table_name = self._safe_filename_token(table_name)
                if str(table_name or '').strip().upper() == 'KNB1' and self._normalize_rule_code(rule_code) in self.RULES_ERROR_EXPORT_KNA1_KTOKD:
                    error_df = self._enrich_error_df_kna1_ktokd(error_df, table_name, rule_code)
                    if 'KTOKD' not in error_df.columns:
                        error_df.insert(0, 'KTOKD', '')
                        error_df.insert(1, 'KTOKD_SOURCE', 'KNA1')
                error_df = self._attach_material_description_to_error_df(error_df)
                try:
                    error_df = self._promote_lookup_columns_in_error_df(error_df)
                except Exception:
                    pass
                filename = f'{rule_code}_{safe_table_name}_errors_{timestamp}.xlsx'
                filepath = os.path.join(errors_dir, filename)
                max_data_rows = self.EXCEL_MAX_ROWS - 1
                if len(error_df) <= max_data_rows:
                    error_df.to_excel(filepath, index=False, engine='openpyxl')
                    sheet_count = 1
                else:
                    sheet_count = 0
                    start = 0
                    with pd.ExcelWriter(filepath, engine='openpyxl') as writer:
                        while start < len(error_df):
                            sheet_count += 1
                            chunk = error_df.iloc[start:start + max_data_rows]
                            chunk.to_excel(writer, sheet_name=f'errors_{sheet_count}', index=False)
                            start += max_data_rows
                try:
                    self._highlight_checked_columns_in_error_xlsx(filepath, error_df)
                except Exception as paint_exc:
                    print(f'   [WARN] {rule_code}: не удалось подсветить проверяемую колонку: {paint_exc}')
                status_msg = f' ({original_error_count:,} всего, сохранено {len(error_df):,})' if is_truncated else f' ({len(error_df):,} строк)'
                if sheet_count > 1:
                    status_msg += f', листов: {sheet_count}'
                print(f'   [INFO] Сохранены ошибки в Excel: {filename}{status_msg}')
                self.saved_error_files[key] = filepath
                saved_count += 1
            except Exception as e:
                print(f'   [ERROR] Ошибка сохранения {key}: {e}')
                traceback.print_exc()
            finally:
                save_done += 1
                progress = getattr(self, 'run_progress', None)
                if progress is not None:
                    progress.update(save_done, save_total, str(error_data.get('rule_code') or key))
        print(f'   Сохранено файлов: {saved_count}')

    def _aggregate_result_score_by_category(self, results):
        """Суммы passed/total по Completeness и Conformity из self.results."""
        buckets = {'Completeness': {'passed': 0, 'total': 0}, 'Conformity': {'passed': 0, 'total': 0}}

        def _cat_key(raw):
            c = str(raw or '').strip().lower()
            if c in ('completeness', 'полнота', 'complete'):
                return 'Completeness'
            if c in ('conformity', 'конформность', 'соответствие'):
                return 'Conformity'
            return None

        for row in results or []:
            if str(row.get('rule_code') or '').strip().upper() in self.GRAY_REPORT_RULES:
                continue
            key = _cat_key(row.get('quality_category'))
            if not key:
                continue
            passed = int(row.get('passed', 0) or 0)
            total = int(row.get('total_records', row.get('total_evaluated', 0)) or 0)
            if total <= 0 and passed > 0:
                total = passed + int(row.get('failed', 0) or 0)
            buckets[key]['passed'] += passed
            buckets[key]['total'] += total
        return buckets

    def _create_result_score_sheet(self, wb, summary_sheet_title: str='Сводка проверок', summary_last_row: Optional[int]=None, results=None):
        """Лист result: взвешенный score по Completeness / Conformity (формулы Excel)."""
        sheet_name = 'result'
        if sheet_name in wb.sheetnames:
            del wb[sheet_name]
        insert_at = 1 if len(wb.sheetnames) >= 1 else 0
        ws = wb.create_sheet(sheet_name, insert_at)
        summary_ref = summary_sheet_title.replace("'", "''")
        data_last_row = summary_last_row if summary_last_row and summary_last_row >= 7 else None
        if data_last_row:
            cat_rng = f"'{summary_ref}'!$D$7:$D${data_last_row}"
            total_rng = f"'{summary_ref}'!$E$7:$E${data_last_row}"
            passed_rng = f"'{summary_ref}'!$F$7:$F${data_last_row}"
            rule_rng = f"'{summary_ref}'!$A$7:$A${data_last_row}"
        else:
            cat_rng = f"'{summary_ref}'!$D:$D"
            total_rng = f"'{summary_ref}'!$E:$E"
            passed_rng = f"'{summary_ref}'!$F:$F"
            rule_rng = f"'{summary_ref}'!$A:$A"
        gray_rule_criteria = ','.join(f'{rule_rng},"<>{code}"' for code in sorted(self.GRAY_REPORT_RULES))
        header_fill = self.colors.get('header', PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid'))
        header_font_white = self.colors.get('header_font', Font(bold=True, color='FFFFFF'))
        ws.cell(row=1, column=1, value='Category')
        for col, title in ((2, 'Weight'), (3, 'Successful'), (4, 'Failed'), (5, 'Total'), (6, '%'), (8, 'Successful'), (9, 'Total'), (10, 'Score')):
            cell = ws.cell(row=1, column=col, value=title)
            cell.font = header_font_white
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal='center', vertical='center')
        categories = (('Completeness', 0.4), ('Conformity', 0.2))
        last_row = 1 + len(categories)
        for row_idx, (category, weight) in enumerate(categories, start=2):
            ws.cell(row=row_idx, column=1, value=category)
            ws.cell(row=row_idx, column=2, value=weight)
            ws.cell(row=row_idx, column=3, value=f'=SUMIFS({passed_rng},{cat_rng},$A{row_idx},{gray_rule_criteria})')
            ws.cell(row=row_idx, column=5, value=f'=SUMIFS({total_rng},{cat_rng},$A{row_idx},{gray_rule_criteria})')
            ws.cell(row=row_idx, column=4, value=f'=E{row_idx}-C{row_idx}')
            ws.cell(row=row_idx, column=6, value=f'=IF(E{row_idx}=0,0,C{row_idx}/E{row_idx})')
        ws.cell(row=2, column=8, value=f'=SUMPRODUCT($B$2:$B${last_row},$C$2:$C${last_row})')
        ws.cell(row=2, column=9, value=f'=SUMPRODUCT($B$2:$B${last_row},$E$2:$E${last_row})')
        ws.cell(row=2, column=10, value='=IF(I2=0,0,H2/I2)')
        for col_letter, width in (('A', 16), ('B', 10), ('C', 14), ('D', 12), ('E', 14), ('F', 10), ('G', 3), ('H', 14), ('I', 14), ('J', 10)):
            ws.column_dimensions[col_letter].width = width
        for row_idx in range(2, last_row + 1):
            ws.cell(row=row_idx, column=2).number_format = '0.0'
            ws.cell(row=row_idx, column=6).number_format = '0.00%'
        ws.cell(row=2, column=10).number_format = '0.00%'
        return ws

    def _create_result_score_sheet_values_only(self, wb, results=None):
        """Лист result только с числами (fallback, если формулы Excel не записались)."""
        sheet_name = 'result'
        if sheet_name in wb.sheetnames:
            del wb[sheet_name]
        insert_at = 1 if len(wb.sheetnames) >= 1 else 0
        ws = wb.create_sheet(sheet_name, insert_at)
        header_fill = self.colors.get('header', PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid'))
        header_font_white = self.colors.get('header_font', Font(bold=True, color='FFFFFF'))
        for col, title in ((1, 'Category'), (2, 'Weight'), (3, 'Successful'), (4, 'Failed'), (5, 'Total'), (6, '%'), (8, 'Successful'), (9, 'Total'), (10, 'Score')):
            cell = ws.cell(row=1, column=col, value=title)
            cell.font = header_font_white
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal='center', vertical='center')
        categories = (('Completeness', 0.4), ('Conformity', 0.2))
        buckets = self._aggregate_result_score_by_category(results or getattr(self, 'results', []))
        weighted_pass = 0.0
        weighted_total = 0.0
        for row_idx, (category, weight) in enumerate(categories, start=2):
            passed_val = int(buckets.get(category, {}).get('passed', 0))
            total_val = int(buckets.get(category, {}).get('total', 0))
            failed_val = max(total_val - passed_val, 0)
            pct_val = (passed_val / total_val) if total_val > 0 else 0.0
            weighted_pass += weight * passed_val
            weighted_total += weight * total_val
            ws.cell(row=row_idx, column=1, value=category)
            ws.cell(row=row_idx, column=2, value=weight)
            ws.cell(row=row_idx, column=3, value=passed_val)
            ws.cell(row=row_idx, column=4, value=failed_val)
            ws.cell(row=row_idx, column=5, value=total_val)
            ws.cell(row=row_idx, column=6, value=pct_val)
            ws.cell(row=row_idx, column=2).number_format = '0.0'
            ws.cell(row=row_idx, column=6).number_format = '0.00%'
        score_val = (weighted_pass / weighted_total) if weighted_total > 0 else 0.0
        ws.cell(row=2, column=8, value=weighted_pass)
        ws.cell(row=2, column=9, value=weighted_total)
        ws.cell(row=2, column=10, value=score_val)
        ws.cell(row=2, column=10).number_format = '0.00%'
        return ws

    def _save_totals_by_table(self, timestamp=None):
        return

    def _rule_owner(self, rule_code: str) -> str:
        owners = getattr(self, '_rule_owners', None)
        if owners is None:
            owners = {}
            path = os.path.join(parent_dir, 'json files', 'rule_owners.json')
            try:
                with open(path, encoding='utf-8') as fh:
                    raw = json.load(fh)
                if isinstance(raw, dict):
                    owners = {
                        code.strip().upper(): owner.strip()
                        for code, owner in raw.items()
                        if not code.strip().startswith('_') and isinstance(owner, str) and owner.strip()
                    }
            except Exception as exc:
                print(f'[WARN] Ответственные не загружены ({path}): {exc}')
            self._rule_owners = owners
        return owners.get(str(rule_code or '').strip().upper(), '')

    def get_rules_by_owner(self) -> dict[str, dict[str, set[str]]]:
        """Активные правила профиля по ответственным и таблицам."""
        self._rule_owners = None
        by_owner = {}
        for table_name, rules in self.load_configuration().items():
            for rule in rules:
                code = rule.get('rule_code')
                owner = self._rule_owner(code) if code else ''
                if owner:
                    by_owner.setdefault(owner, {}).setdefault(table_name, set()).add(code)
        return by_owner

    REPORT_OWNER_GROUPS = (
        ('Sales&Master Data', ('Master Data', 'Master Data Name&Address')),
        ('MTC', ('MTC', 'MTC/Contact Person')),
        ('RTM', ('RTM_CCAF', 'RTM_CCC', 'RTM_RED', 'RTM_Visits')),
        ('DEO', ('DEO',)),
        ('Dispatch', ('Dispatch', 'Dispatch_GEO')),
    )

    def _apply_sheet_zoom(self, wb):
        scales = {'report': 60, 'сводка проверок': 85, 'result': 100}
        for name in wb.sheetnames:
            scale = scales.get(str(name).strip().lower())
            if scale:
                wb[name].sheet_view.zoomScale = scale

    def _report_period_label(self, summary_ws) -> str:
        months = (
            'январь', 'февраль', 'март', 'апрель', 'май', 'июнь',
            'июль', 'август', 'сентябрь', 'октябрь', 'ноябрь', 'декабрь',
        )
        text = ''
        for row in range(1, 8):
            for col in range(1, 8):
                value = summary_ws.cell(row, col).value
                if value and 'Дата проверки' in str(value):
                    text = str(value)
                    break
            if text:
                break
        year = month = None
        dated = re.search(r'(20\d{2})[-./](\d{1,2})[-./](\d{1,2})', text or '')
        if dated:
            year, month = int(dated.group(1)), int(dated.group(2))
        else:
            month_year = re.search(r'(\d{1,2})[./](20\d{2})', text or '')
            if month_year:
                month, year = int(month_year.group(1)), int(month_year.group(2))
        if not year or not month or not 1 <= month <= 12:
            return ''
        if month == 1:
            year -= 1
            month = 12
        else:
            month -= 1
        name = months[month - 1]
        return f'Период: {name[:1].upper()}{name[1:]} {year}'

    def _create_report_sheet(self, wb, summary_sheet_title: str, summary_last_row: Optional[int], ordered_results, summary_columns=None, data_start: int=7, *, report_owners: set[str] | None=None):
        """Лист Report: итог с весами, сводка по ответственным и десять правил с наибольшим числом ошибок."""
        sheet_name = 'Report'
        if sheet_name in wb.sheetnames:
            del wb[sheet_name]
        if 'result' in wb.sheetnames:
            del wb['result']
        ws = wb.create_sheet(sheet_name, 0)
        cols = dict(summary_columns or {'code': 'A', 'desc': 'B', 'owner': 'C', 'total': 'E', 'errors': 'G'})
        cols.setdefault('category', 'D')
        cols.setdefault('passed', 'F')
        first = data_start if data_start and data_start >= 1 else 7
        last = summary_last_row if summary_last_row and summary_last_row >= first else first
        ref = summary_sheet_title.replace("'", "''")
        owner_rng = f"'{ref}'!${cols['owner']}${first}:${cols['owner']}${last}"
        total_rng = f"'{ref}'!${cols['total']}${first}:${cols['total']}${last}"
        err_rng = f"'{ref}'!${cols['errors']}${first}:${cols['errors']}${last}"
        orange = 'E87722'
        orange_deep = 'C65A12'
        cream = 'FFF6EE'
        sand = 'FDE6D2'
        ink = '2B2B2B'
        line = 'E8C4A8'
        fill_header = PatternFill(start_color=orange, end_color=orange, fill_type='solid')
        fill_total = PatternFill(start_color='F6D7BE', end_color='F6D7BE', fill_type='solid')
        fill_white = PatternFill(start_color='FFFFFF', end_color='FFFFFF', fill_type='solid')
        fill_alt = PatternFill(start_color=cream, end_color=cream, fill_type='solid')
        fill_group = PatternFill(start_color=sand, end_color=sand, fill_type='solid')
        font_section = Font(name='Calibri', size=13, bold=True, color=orange_deep)
        font_header = Font(name='Calibri', size=11, bold=True, color='FFFFFF')
        font_body = Font(name='Calibri', size=11, color=ink)
        font_error = Font(name='Calibri', size=11, bold=True, color=orange_deep)
        font_total = Font(name='Calibri', size=11, bold=True, color=ink)
        center = Alignment(horizontal='center', vertical='center', wrap_text=True)
        left = Alignment(horizontal='left', vertical='center', wrap_text=True)
        right = Alignment(horizontal='right', vertical='center')
        thin = Border(
            left=Side(style='thin', color=line),
            right=Side(style='thin', color=line),
            top=Side(style='thin', color=line),
            bottom=Side(style='thin', color=line),
        )
        summary_ws = wb[summary_sheet_title]
        period = ws.cell(row=1, column=1, value=self._report_period_label(summary_ws))
        period.font = Font(name='Calibri', size=12, bold=True, color=orange_deep)
        period.alignment = Alignment(horizontal='left', vertical='bottom')
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=6)
        ws.row_dimensions[1].height = 26
        cat_rng = f"'{ref}'!${cols['category']}${first}:${cols['category']}${last}"
        passed_rng = f"'{ref}'!${cols['passed']}${first}:${cols['passed']}${last}"
        rule_rng = f"'{ref}'!${cols['code']}${first}:${cols['code']}${last}"
        gray_rule_criteria = ','.join(f'{rule_rng},"<>{code}"' for code in sorted(self.GRAY_REPORT_RULES))
        for col, header in enumerate(('Категория', 'Вес', 'Корректные записи', 'Ошибочные записи', 'Всего записей', '%'), 1):
            cell = ws.cell(row=2, column=col, value=header)
            cell.fill = fill_header
            cell.font = font_header
            cell.alignment = center
            cell.border = thin
        ws.row_dimensions[2].height = 24
        for offset, (category, title, weight) in enumerate((('Completeness', 'Полнота', 0.4), ('Conformity', 'Соответствие', 0.2))):
            score_row = 3 + offset
            zebra = fill_white if offset % 2 == 0 else fill_alt
            values = (
                title,
                weight,
                f'=SUMIFS({passed_rng},{cat_rng},"{category}",{gray_rule_criteria})',
                f'=E{score_row}-C{score_row}',
                f'=SUMIFS({total_rng},{cat_rng},"{category}",{gray_rule_criteria})',
                f'=IF(E{score_row}=0,0,C{score_row}/E{score_row})',
            )
            for col, value in enumerate(values, 1):
                cell = ws.cell(row=score_row, column=col, value=value)
                cell.fill = zebra
                cell.font = font_body
                cell.border = thin
                cell.alignment = left if col == 1 else right
            ws.cell(row=score_row, column=2).number_format = '0.0'
            for col in (3, 4, 5):
                ws.cell(row=score_row, column=col).number_format = '#,##0'
            ws.cell(row=score_row, column=6).number_format = '0.00%'
            ws.row_dimensions[score_row].height = 20
        total_row = 5
        total_values = (
            'Итого',
            None,
            '=SUMPRODUCT($B$3:$B$4,$C$3:$C$4)',
            '=E5-C5',
            '=SUMPRODUCT($B$3:$B$4,$E$3:$E$4)',
            '=IF(E5=0,0,C5/E5)',
        )
        for col, value in enumerate(total_values, 1):
            cell = ws.cell(row=total_row, column=col, value=value)
            cell.fill = fill_total
            cell.font = font_total
            cell.border = thin
            cell.alignment = left if col == 1 else right
        ws.merge_cells(start_row=total_row, start_column=1, end_row=total_row, end_column=2)
        for col in (3, 4, 5):
            ws.cell(row=total_row, column=col).number_format = '#,##0'
        ws.cell(row=total_row, column=6).number_format = '0.00%'
        ws.row_dimensions[total_row].height = 22
        ws.cell(row=6, column=1, value='Сводка по ответственным').font = font_section
        ws.merge_cells(start_row=6, start_column=1, end_row=6, end_column=5)
        ws.row_dimensions[6].height = 22
        owner_header_cells = (
            (1, 'Функция'),
            (3, 'Ответственный'),
            (4, 'Всего записей'),
            (5, 'Ошибочные записи'),
        )
        for col, header in owner_header_cells:
            cell = ws.cell(row=7, column=col, value=header)
            cell.fill = fill_header
            cell.font = font_header
            cell.alignment = center
            cell.border = thin
        ws.merge_cells(start_row=7, start_column=1, end_row=7, end_column=2)
        ws.cell(row=7, column=2).fill = fill_header
        ws.cell(row=7, column=2).border = thin
        ws.cell(row=7, column=2).font = font_header
        ws.row_dimensions[7].height = 24
        code_idx = column_index_from_string(cols['code'])
        err_idx = column_index_from_string(cols['errors'])
        ranked = []
        for src in range(first, last + 1):
            raw = summary_ws.cell(src, code_idx).value
            if raw is None or str(raw).strip() == '':
                continue
            code = str(raw).strip()
            if code.upper() in self.GRAY_REPORT_RULES:
                continue
            failed = summary_ws.cell(src, err_idx).value
            try:
                failed_n = int(failed)
            except (TypeError, ValueError):
                try:
                    failed_n = int(float(str(failed).replace(' ', '').replace(',', '.')))
                except (TypeError, ValueError):
                    failed_n = 0
            ranked.append((failed_n, code, src))
        if not ranked:
            for result in ordered_results or []:
                code = str(result.get('rule_code') or '').strip()
                if not code or code.upper() in self.GRAY_REPORT_RULES:
                    continue
                failed = result.get('failed', 0)
                try:
                    failed_n = int(failed)
                except (TypeError, ValueError):
                    failed_n = 0
                ranked.append((failed_n, code, None))
        ranked.sort(key=lambda item: (-item[0], item[1]))
        top_rows = ranked[:10]
        row = 8
        owner_groups = self.REPORT_OWNER_GROUPS
        if report_owners is not None:
            grouped = {member for _, members in owner_groups for member in members}
            other_owners = tuple(sorted(report_owners - grouped, key=str.casefold))
            owner_groups = tuple(
                (group, tuple(member for member in members if member in report_owners))
                for group, members in owner_groups
            ) + (('Прочие', other_owners),)
        for group_name, members in owner_groups:
            if not members:
                continue
            block_start = row
            for index, member in enumerate(members):
                zebra = fill_alt if index % 2 else fill_white
                group_cell = ws.cell(row=row, column=1, value=group_name if index == 0 else None)
                group_pad = ws.cell(row=row, column=2, value=None)
                member_cell = ws.cell(row=row, column=3, value=member)
                total_cell = ws.cell(row=row, column=4, value=f'=SUMIF({owner_rng},C{row},{total_rng})')
                err_cell = ws.cell(row=row, column=5, value=f'=SUMIF({owner_rng},C{row},{err_rng})')
                group_cell.fill = fill_group
                group_cell.font = Font(name='Calibri', size=11, bold=True, color=orange_deep)
                group_cell.alignment = center
                group_cell.border = thin
                group_pad.fill = fill_group
                group_pad.border = thin
                for cell, align in ((member_cell, left), (total_cell, right), (err_cell, right)):
                    cell.fill = zebra
                    cell.font = font_error if cell is err_cell else font_body
                    cell.alignment = align
                    cell.border = thin
                total_cell.number_format = '#,##0'
                err_cell.number_format = '#,##0'
                ws.row_dimensions[row].height = 20
                row += 1
            ws.merge_cells(start_row=block_start, start_column=1, end_row=row - 1, end_column=2)
            total_label = ws.cell(row=row, column=1, value=f'{group_name} — итог')
            ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=3)
            total_checks = ws.cell(row=row, column=4, value=f'=SUM(D{block_start}:D{row - 1})')
            total_errors = ws.cell(row=row, column=5, value=f'=SUM(E{block_start}:E{row - 1})')
            for cell, align in (
                (total_label, left),
                (ws.cell(row=row, column=2), left),
                (ws.cell(row=row, column=3), left),
                (total_checks, right),
                (total_errors, right),
            ):
                cell.fill = fill_total
                cell.font = font_total
                cell.alignment = align
                cell.border = thin
            total_checks.number_format = '#,##0'
            total_errors.number_format = '#,##0'
            ws.row_dimensions[row].height = 22
            row += 1
        ws.cell(row=row, column=1, value='Топ-10 правил по количеству ошибок').font = font_section
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=6)
        ws.row_dimensions[row].height = 22
        row += 1
        top_header_cells = ((1, 'Код правила'), (2, 'Описание'), (4, 'Ответственный'), (5, 'Всего записей'), (6, 'Ошибочные записи'))
        for col, header in top_header_cells:
            cell = ws.cell(row=row, column=col, value=header)
            cell.fill = fill_header
            cell.font = font_header
            cell.alignment = center
            cell.border = thin
        ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=3)
        ws.cell(row=row, column=3).fill = fill_header
        ws.cell(row=row, column=3).border = thin
        ws.cell(row=row, column=3).font = font_header
        ws.row_dimensions[row].height = 24
        row += 1
        top_start = row
        desc_idx = column_index_from_string(cols['desc'])
        owner_idx = column_index_from_string(cols['owner'])

        def wrapped_lines(text, width_chars):
            text = str(text or '').replace('\r', '').strip()
            if not text:
                return 1
            lines = 0
            for paragraph in text.split('\n'):
                words = paragraph.split()
                if not words:
                    lines += 1
                    continue
                used = 0
                lines += 1
                for word in words:
                    piece = len(word) if used == 0 else len(word) + 1
                    if used and used + piece > width_chars:
                        lines += 1
                        used = len(word)
                    else:
                        used += piece
            return max(lines, 1)

        for offset, (failed_n, code, src) in enumerate(top_rows):
            zebra = fill_alt if offset % 2 else fill_white
            code_cell = ws.cell(row=row, column=1, value=code)
            if src:
                desc_cell = ws.cell(row=row, column=2, value=f'=IF(\'{ref}\'!{cols["desc"]}{src}="","",\'{ref}\'!{cols["desc"]}{src})')
                owner_cell = ws.cell(row=row, column=4, value=f'=IF(\'{ref}\'!{cols["owner"]}{src}="","",\'{ref}\'!{cols["owner"]}{src})')
                total_cell = ws.cell(row=row, column=5, value=f'=IF(\'{ref}\'!{cols["total"]}{src}="","",\'{ref}\'!{cols["total"]}{src})')
                err_cell = ws.cell(row=row, column=6, value=f'=IF(\'{ref}\'!{cols["errors"]}{src}="","",\'{ref}\'!{cols["errors"]}{src})')
            else:
                desc_cell = ws.cell(row=row, column=2, value='')
                owner_cell = ws.cell(row=row, column=4, value='')
                total_cell = ws.cell(row=row, column=5, value='')
                err_cell = ws.cell(row=row, column=6, value='')
            desc_pad = ws.cell(row=row, column=3, value=None)
            for cell, align, font in (
                (code_cell, left, font_body),
                (desc_cell, left, font_body),
                (desc_pad, left, font_body),
                (owner_cell, left, font_body),
                (total_cell, right, font_body),
                (err_cell, right, font_error),
            ):
                cell.fill = zebra
                cell.font = font
                cell.alignment = align
                cell.border = thin
            ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=3)
            total_cell.number_format = '#,##0'
            err_cell.number_format = '#,##0'
            if src:
                desc_text = summary_ws.cell(src, desc_idx).value
                owner_text = summary_ws.cell(src, owner_idx).value
            else:
                desc_text = ''
                owner_text = ''
            line_count = max(wrapped_lines(desc_text, 46), wrapped_lines(owner_text, 16), wrapped_lines(code, 16))
            ws.row_dimensions[row].height = 10 + line_count * 16
            row += 1
        if top_rows:
            ws.conditional_formatting.add(
                f'F{top_start}:F{top_start + len(top_rows) - 1}',
                DataBarRule(start_type='num', start_value=0, end_type='max', color=orange, showValue=True, minLength=0, maxLength=100),
            )
        widths = {'A': 18, 'B': 10, 'C': 42, 'D': 18, 'E': 16, 'F': 14, 'G': 3, 'H': 16, 'I': 14, 'J': 12}
        for letter, width in widths.items():
            ws.column_dimensions[letter].width = width
        ws.sheet_view.showGridLines = False
        self._apply_sheet_zoom(wb)
        ws.page_setup.orientation = 'landscape'
        ws.page_setup.fitToPage = True
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 1
        ws.page_setup.paperSize = ws.PAPERSIZE_A4
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.sheet_properties.tabColor = orange
        wb.active = ws
        return ws

    def _report_xlsx_candidates(self):
        folder = getattr(self, 'output_dir', None)
        prefix = str(getattr(self, 'report_prefix', '') or '').strip()
        dated = []
        undated = []
        if not folder or not os.path.isdir(folder):
            return []
        for name in os.listdir(folder):
            if name.startswith('~$') or not name.lower().endswith('.xlsx'):
                continue
            if prefix and not os.path.basename(name).startswith(prefix):
                continue
            path = os.path.join(folder, name)
            if not os.path.isfile(path):
                continue
            stamp = re.search(r'(\d{4}-\d{2}-\d{2}_\d{2}-\d{2}-\d{2})', name)
            if not stamp:
                undated.append((datetime.fromtimestamp(os.path.getmtime(path)), path))
                continue
            try:
                when = datetime.strptime(stamp.group(1), '%Y-%m-%d_%H-%M-%S')
            except ValueError:
                undated.append((datetime.fromtimestamp(os.path.getmtime(path)), path))
                continue
            dated.append((when, path))
        dated.sort(key=lambda item: item[0], reverse=True)
        undated.sort(key=lambda item: item[0], reverse=True)
        return [path for _, path in dated] + [path for _, path in undated]

    def _summary_layout(self, wb):
        sheets = []
        for name in wb.sheetnames:
            if str(name).strip().lower() == 'сводка проверок':
                sheets.insert(0, wb[name])
            else:
                sheets.append(wb[name])
        for ws in sheets:
            for row in range(1, 21):
                found = None
                labels = {}
                for col in range(1, 40):
                    text = str(ws.cell(row, col).value or '').strip()
                    if not text:
                        continue
                    labels[text] = get_column_letter(col)
                    if text == 'Код правила':
                        found = row
                if not found:
                    continue
                needed = {
                    'code': 'Код правила',
                    'desc': 'Описание',
                    'owner': 'Ответственный',
                    'total': 'Всего записей',
                    'errors': 'Ошибок',
                }
                if any(title not in labels for title in needed.values()):
                    return None
                found_cols = {key: labels[title] for key, title in needed.items()}
                if 'Категория' in labels:
                    found_cols['category'] = labels['Категория']
                if 'Успешно' in labels:
                    found_cols['passed'] = labels['Успешно']
                return ws, found, found_cols
        return None

    def _drop_duplicate_summary_rule_rows(self, summary_ws, header_row, code_col):
        """Убирает из сводки вторую строку с тем же кодом правила."""
        code_idx = column_index_from_string(code_col)
        seen = set()
        drop_rows = []
        dropped_codes = []
        for row in range(header_row + 1, (summary_ws.max_row or header_row) + 1):
            raw = summary_ws.cell(row, code_idx).value
            if raw is None or str(raw).strip() == '':
                continue
            key = str(raw).strip().upper()
            if key in seen:
                drop_rows.append(row)
                dropped_codes.append(key)
            else:
                seen.add(key)
        for row in reversed(drop_rows):
            summary_ws.delete_rows(row, 1)
        if dropped_codes:
            print(f'[INFO] Повторные строки правил убраны ({len(dropped_codes)}): {", ".join(dropped_codes)}')
        return dropped_codes

    def _named_report_path(self, filename=None):
        filename = str(filename or '').strip().strip('"').strip("'")
        if not filename:
            filename = 'quality_check_report(НОЯБРЬ).xlsx'
        if not filename.lower().endswith('.xlsx'):
            filename += '.xlsx'
        if os.path.isfile(filename):
            return os.path.abspath(filename)
        folders = []
        out = getattr(self, 'output_dir', None)
        if out:
            folders.append(out)
            folders.append(os.path.dirname(os.path.abspath(out)))
        home = os.path.expanduser('~')
        folders.append(os.path.join(home, 'Downloads'))
        folders.append(os.path.join(home, 'Desktop'))
        seen = set()
        for folder in folders:
            if not folder:
                continue
            key = os.path.normcase(os.path.abspath(folder))
            if key in seen or not os.path.isdir(folder):
                continue
            seen.add(key)
            path = os.path.join(folder, filename)
            if os.path.isfile(path):
                return path
        return None

    def refresh_report_sheet_from_latest(self, filename=None, output_name=None):
        """Новый Excel из quality_check_report(НОЯБРЬ): без повторных правил, лист Report заново."""
        from openpyxl import load_workbook
        named = self._named_report_path(filename)
        label = str(filename or '').strip().strip('"').strip("'") or 'quality_check_report(НОЯБРЬ).xlsx'
        if not label.lower().endswith('.xlsx'):
            label += '.xlsx'
        if not named:
            print(f'[INFO] Не найден {label} в папке отчётов, в корне проекта, в Загрузках или на рабочем столе')
            return None
        candidates = [named]
        print(f'[INFO] Источник: {named}')
        for path in candidates:
            try:
                probe = load_workbook(path)
            except Exception as exc:
                print(f'[WARN] Не открылся {path}: {exc}')
                continue
            layout = self._summary_layout(probe)
            probe.close()
            if layout is None:
                print(f'[INFO] Пропуск {os.path.basename(path)}: нет сводки с кодом, описанием, ответственным, всего и ошибок')
                continue
            stamp = datetime.now().strftime('%Y-%m-%d_%H-%M-%S')
            out_dir = getattr(self, 'output_dir', None) or os.path.dirname(path)
            os.makedirs(out_dir, exist_ok=True)
            chosen = str(output_name or '').strip().strip('"').strip("'")
            if chosen:
                if not chosen.lower().endswith('.xlsx'):
                    chosen += '.xlsx'
                chosen = re.sub(r'[\\/:*?"<>|]+', '_', chosen)
                new_path = os.path.join(out_dir, chosen)
            else:
                new_path = os.path.join(
                    out_dir,
                    f'{self._safe_filename_token(self.report_prefix)}_{stamp}.xlsx',
                )
            shutil.copy2(path, new_path)
            print(f'[INFO] Новый отчёт из {os.path.basename(path)} -> {os.path.basename(new_path)}')
            try:
                wb = load_workbook(new_path)
            except Exception as exc:
                print(f'[ERROR] Не открылась копия {new_path}: {exc}')
                return None
            layout = self._summary_layout(wb)
            if layout is None:
                wb.close()
                print(f'[ERROR] В копии нет сводки: {new_path}')
                return None
            summary_ws, header_row, cols = layout
            self._drop_duplicate_summary_rule_rows(summary_ws, header_row, cols['code'])
            data_start = header_row + 1
            code_idx = column_index_from_string(cols['code'])
            err_idx = column_index_from_string(cols['errors'])
            last = header_row
            results = []
            for row in range(data_start, (summary_ws.max_row or header_row) + 1):
                code = summary_ws.cell(row, code_idx).value
                if code is None or str(code).strip() == '':
                    continue
                last = row
                results.append({'rule_code': str(code).strip(), 'failed': summary_ws.cell(row, err_idx).value})
            self._create_report_sheet(
                wb,
                summary_sheet_title=summary_ws.title,
                summary_last_row=last,
                ordered_results=results,
                summary_columns=cols,
                data_start=data_start,
            )
            try:
                wb.save(new_path)
            except Exception as exc:
                wb.close()
                print(f'[ERROR] Не удалось записать {new_path}: {exc}')
                return None
            wb.close()
            print(f'[INFO] Лист Report обновлён в новом файле: {new_path}')
            return new_path
        print('[INFO] Подходящий отчёт со сводкой не найден')
        return None

    def _create_correct_report(self, report_name: str='quality_check_report', timestamp=None, *, report_owners: set[str] | None=None):
        """Пишет книгу сводки и лист Report после прогона."""
        try:
            if not self.results:
                print(f'\n[INFO] Нет данных для отчета')
                progress = getattr(self, 'run_progress', None)
                if progress is not None:
                    progress.update(4, 4, 'нет данных')
                return
            if timestamp is None:
                timestamp = datetime.now().strftime('%Y-%m-%d_%H-%M-%S')
            excel_path = os.path.join(self.output_dir, f'{self._safe_filename_token(report_name)}_{timestamp}.xlsx')
            wb = Workbook()
            ws = wb.active
            ws.title = 'Сводка проверок'
            ws['A1'] = 'СВОДКА ПРОВЕРОК КАЧЕСТВА ДАННЫХ'
            ws['A1'].font = Font(bold=True, size=14)
            ws['A2'] = f'Настройки: все ошибки в Excel, до {self.EXCEL_MAX_ROWS - 1:,} строк на лист'
            ws['A2'].font = Font(size=10)
            ws['A5'] = 'Для таблицы ADR2: «Всего записей» считается по внутренним фильтрам (ADDRNUMBER+PARTNER) для правила, отдельный список записей сейчас не формируется автоматически.'
            ws['A5'].font = Font(size=9, italic=True)
            check_date = self.results[0].get('check_date', '') if self.results else ''
            ws['A3'] = f'Дата проверки: {check_date}'
            ws['A3'].font = Font(size=9, italic=True)
            ws['A4'] = ''
            if report_owners is not None:
                ws['A4'] = f"Мини-отчёт. Ответственные: {', '.join(sorted(report_owners, key=str.casefold))}"
            headers = [
                'Код правила', 'Описание', 'Ответственный', 'Категория',
                'Всего записей', 'Успешно', 'Ошибок', '% успеха', 'Статус',
                'Таблица', 'Колонка', 'Комментарии',
                'Время (сек)', 'Список записей (файл)', 'Файл ошибок',
            ]
            status_col = headers.index('Статус') + 1
            failed_col = headers.index('Ошибок') + 1
            link_cols = {
                headers.index('Список записей (файл)') + 1,
                headers.index('Файл ошибок') + 1,
            }
            for col_num, header in enumerate(headers, 1):
                cell = ws.cell(row=6, column=col_num, value=header)
                cell.fill = self.colors['header']
                cell.font = self.colors['header_font']
                cell.alignment = Alignment(horizontal='center', vertical='center')
            row_num = 7
            ordered_results = sorted(
                self.results,
                key=lambda r: (
                    str(r.get('table_name') or ''),
                    str(r.get('rule_code') or ''),
                ),
            )
            for result in ordered_results:
                table_name = result.get('table_name', '')
                if table_name in self.DFKKBPTAXNUM_ALIASES:
                    table_display = 'DFKKBPTAXNUM'
                else:
                    table_display = table_name
                is_adr2 = str(table_name or '').strip().upper() == 'ADR2'
                if is_adr2 and result.get('filtered_adr2_count') is not None:
                    total_rec_display = result.get('filtered_adr2_count')
                    list_file_display = result.get('filtered_adr2_file', '') or ''
                else:
                    total_rec_display = result.get('total_records', 0)
                    list_file_display = ''
                error_file_display = result.get('error_file_path', '') or result.get('error_file', 'Нет')
                comments = result.get('comments', '')
                shade_gray = str(result.get('rule_code') or '').strip().upper() in self.GRAY_REPORT_RULES
                if shade_gray and self.GRAY_REPORT_NOTE not in str(comments or ''):
                    comments = f'{comments} {self.GRAY_REPORT_NOTE}'.strip() if str(comments or '').strip() else self.GRAY_REPORT_NOTE
                owner = self._rule_owner(result.get('rule_code', ''))
                values = [
                    result.get('rule_code', ''), result.get('rule_description', ''), owner,
                    result.get('quality_category', ''), total_rec_display, result.get('passed', 0),
                    result.get('failed', 0), result.get('success_rate_%', 0), result.get('status', ''),
                    table_display, result.get('column_checked', ''), comments,
                    result.get('execution_time_sec', 0), list_file_display, error_file_display,
                ]
                for col_num, value in enumerate(values, 1):
                    cell = ws.cell(row=row_num, column=col_num, value=value)
                    cell.font = self.colors['normal_font']
                    if shade_gray:
                        cell.fill = self.colors['gray']
                        cell.font = self.colors['gray_font']
                    if col_num in link_cols and value and isinstance(value, str) and os.path.isfile(value):
                        try:
                            path_uri = 'file:///' + value.replace('\\', '/').lstrip('/')
                            cell.hyperlink = path_uri
                            link_color = '595959' if shade_gray else '0563C1'
                            cell.font = Font(name='Calibri', size=11, color=link_color, underline='single')
                        except Exception:
                            pass
                    if shade_gray:
                        continue
                    if col_num == status_col:
                        status_color = result.get('status_color', '')
                        if status_color == 'green':
                            cell.fill = self.colors['green']
                            cell.font = Font(color='000000', bold=True)
                        elif status_color == 'red':
                            cell.fill = self.colors['red']
                            cell.font = Font(color='000000', bold=True)
                        elif status_color == 'orange':
                            cell.fill = self.colors['orange']
                            cell.font = Font(color='000000', bold=True)
                        elif status_color == 'dark_red':
                            cell.fill = self.colors['dark_red']
                            cell.font = Font(color='000000', bold=True)
                    elif col_num == failed_col:
                        failed_count = result.get('failed', 0)
                        if failed_count == 0:
                            cell.fill = self.colors['green']
                            cell.font = Font(color='000000', bold=True)
                        elif failed_count > self.MAX_ERRORS_TO_SAVE:
                            cell.fill = self.colors['orange']
                            cell.font = Font(color='000000', bold=True)
                        else:
                            cell.fill = self.colors['red']
                            cell.font = Font(color='000000', bold=True)
                row_num += 1
            for column in ws.columns:
                max_length = 0
                column_letter = column[0].column_letter
                for cell in column:
                    try:
                        if len(str(cell.value)) > max_length:
                            max_length = len(str(cell.value))
                    except:
                        pass
                adjusted_width = min(max_length + 2, 50)
                ws.column_dimensions[column_letter].width = adjusted_width
            ws.column_dimensions['A'].width = 16
            title_span = len(headers)
            for title_row in (1, 2, 3, 5):
                ws.merge_cells(start_row=title_row, start_column=1, end_row=title_row, end_column=title_span)
            if report_owners is not None:
                ws.merge_cells(start_row=4, start_column=1, end_row=4, end_column=title_span)
            progress = getattr(self, 'run_progress', None)
            if progress is not None:
                progress.update(1, 4, 'сводка')
            try:
                self._create_report_sheet(
                    wb, summary_sheet_title=ws.title, summary_last_row=row_num - 1,
                    ordered_results=ordered_results, report_owners=report_owners,
                )
            except Exception as report_err:
                print(f'\n[WARN] Лист Report: {report_err}')
                traceback.print_exc()
            if progress is not None:
                progress.update(2, 4, 'лист Report')
            self._apply_sheet_zoom(wb)
            wb.save(excel_path)
            if progress is not None:
                progress.update(3, 4, 'запись Excel')
            self.last_report_path = excel_path
            stable_path = os.path.join(self.output_dir, f'{self._safe_filename_token(report_name)}.xlsx')
            try:
                shutil.copy2(excel_path, stable_path)
                self.last_stable_report_path = stable_path
            except Exception as copy_err:
                print(f'\n[WARN] Не удалось обновить копию отчёта {stable_path}: {copy_err}')
            if progress is not None:
                progress.update(4, 4, 'копия отчёта')
            print(f'\n[INFO] Цветной отчет сохранен: {excel_path}')
            if getattr(self, 'last_stable_report_path', None):
                print(f'[INFO] Актуальная копия отчёта: {self.last_stable_report_path}')
        except Exception as e:
            print(f'\n[ERROR] Ошибка при создании отчета: {e}')
            traceback.print_exc()

    def _print_final_statistics(self):
        total_rules = self.processed_rules + self.skipped_rules
        successful_rules = len([r for r in self.results if r.get('status') == 'УСПЕШНО'])
        failed_rules = len([r for r in self.results if r.get('status') == 'ОШИБКИ'])
        suspicious_rules = len([r for r in self.results if r.get('status') == 'ПОДОЗРИТЕЛЬНО'])
        mass_rules = len([r for r in self.results if r.get('status') == 'МАССОВЫЕ ОШИБКИ'])
        print(f'\n' + '=' * 100)
        print(f'\x1b[1mИТОГОВАЯ СТАТИСТИКА:\x1b[0m')
        print(f'=' * 100)
        print(f'Всего правил: \x1b[1m{total_rules}\x1b[0m')
        print(f'  [OK] Успешно:      \x1b[92m{successful_rules:4d}\x1b[0m ({successful_rules / total_rules * 100:.1f}%)')
        print(f'  [!] Ошибки:       \x1b[91m{failed_rules:4d}\x1b[0m ({failed_rules / total_rules * 100:.1f}%)')
        print(f'  [!] Подозрительные: \x1b[93m{suspicious_rules:4d}\x1b[0m ({suspicious_rules / total_rules * 100:.1f}%)')
        print(f'  ⚡ Массовые:      \x1b[91m{mass_rules:4d}\x1b[0m ({mass_rules / total_rules * 100:.1f}%)')
        print(f'  ↻ Пропущено:    \x1b[90m{self.skipped_rules:4d}\x1b[0m ({self.skipped_rules / total_rules * 100:.1f}%)')
        print(f'=' * 100)
        if suspicious_rules > 0:
            print(f'\n\x1b[93mПОДОЗРИТЕЛЬНЫЕ ПРАВИЛА (требуют проверки логики):\x1b[0m')
            suspicious_list = [r for r in self.results if r.get('status') in ['ПОДОЗРИТЕЛЬНО', 'МАССОВЫЕ ОШИБКИ']]
            for rule in suspicious_list[:10]:
                rc = rule.get('rule_code', '')
                tn = rule.get('table_name', '')
                failed = rule.get('failed', 0)
                rate = rule.get('success_rate_%', 0)
                print(f'  • {rc:20} - {tn:15} - {failed:,} ошибок ({rate:.1f}% успеха)')
        overall_time = time.time() - self.start_time
        print(f'\nВремя выполнения: {overall_time:.2f} сек')
        if overall_time > 0:
            print(f'Скорость: {self.processed_rules / overall_time:.1f} правил/сек')

    def _safe_filename_token(self, value):
        s = str(value or '').strip()
        if not s:
            return 'unknown'
        s = re.sub('[\\\\/:*?"<>|]+', '_', s)
        s = re.sub('\\s+', '_', s)
        s = re.sub('_+', '_', s).strip('._')
        return s or 'unknown'

class InequalityValidator:

    def __init__(self, rule_info):
        self.rule_info = rule_info

    def validate(self, df, column_name, second_column=None, **kwargs):
        total_rows = len(df)
        if not second_column:
            second_column = self._find_second_column(df.columns, column_name)
        if not second_column or second_column not in df.columns:
            print(f'      [WARN] Вторая колонка не найдена для сравнения')
            return (total_rows, 0, pd.DataFrame())
        v1 = df[column_name].astype(str).str.strip().str.lower().fillna('')
        v2 = df[second_column].astype(str).str.strip().str.lower().fillna('')
        both_filled = (v1 != '') & (v2 != '')
        equal = v1 == v2
        error_mask = both_filled & equal
        error_indices = df.index[error_mask].tolist()
        error_count = len(error_indices)
        if error_count > 0:
            error_df = df.loc[error_indices].copy()
            error_df['error_type'] = 'DUPLICATE_VALUES'
            error_df['error_message'] = f'{column_name} не должно быть равно {second_column}'
            error_df['DQ_COLUMN_CHECKED_1'] = column_name
            error_df['DQ_COLUMN_CHECKED_2'] = second_column
        else:
            error_df = pd.DataFrame()
        return (total_rows, error_count, error_df)

    def _find_second_column(self, available_columns, first_column):
        first_lower = first_column.lower()
        if '2' in first_lower or 'org2' in first_lower or 'name2' in first_lower:
            for col in available_columns:
                col_lower = col.lower()
                if '1' in col_lower or 'org1' in col_lower or 'name1' in col_lower:
                    return col
        return None
__all__ = ['FastDataQualityChecker', 'InequalityValidator']