"""Кэш таблиц в памяти.
Сначала parquet, если его нет — чтение SQLite. Вместе с выбранной таблицей
подтягиваются справочники и связанные таблицы (для ADR2 это BUT020, KNA1, KNVV)."""

import gc
import os
import json
import re
import sqlite3
import warnings
from datetime import datetime
import pandas as pd

warnings.filterwarnings('ignore', message='invalid value encountered in cast', category=RuntimeWarning)
from concurrent.futures import ThreadPoolExecutor
from utils.empty_rows import fully_empty_rows_mask
from utils.sqlite_safe import connect_sqlite, find_dq_project_root
try:
    import asyncio
    import aiosqlite
    _HAS_AIOSQLITE = True
except ImportError:
    _HAS_AIOSQLITE = False
TERMINAL_SYMBOLS_LOCAL = {'SUCCESS': '[OK]', 'ERROR': '[ERROR]', 'WARNING': '[WARN]', 'INFO': '[INFO]', 'SKIP': '[SKIP]', 'ROCKET': '[START]', 'GEAR': '[PROC]', 'MAGNIFYING_GLASS': '[CHECK]', 'CHECKMARK': '[DONE]', 'CHART_UP': '[STAT+]', 'CHART_DOWN': '[STAT-]', 'CLIPBOARD': '[CLIP]', 'FILE_FOLDER': '[DIR]', 'PAGE': '[FILE]', 'TABLE': '[TABLE]', 'COLUMN': '[COL]', 'BOOKS': '[DATA]', 'SAVE': '[SAVE]', 'TARGET': '[TARGET]', 'PALETTE': '[STYLE]', 'CELEBRATION': '[DONE]', 'BAR_CHART': '[CHART]', 'MEMO': '[NOTE]'}


def _term(symbol_name: str) -> str:
    return TERMINAL_SYMBOLS_LOCAL.get(symbol_name, '')


def _notify_load_progress(manager, loaded, total, table_name):
    hook = getattr(manager, 'progress_hook', None)
    if hook is None:
        return
    try:
        hook(loaded, total, table_name)
    except Exception:
        pass

class MemoryManager:
    """Держит таблицы в RAM и дочитывает из SQLite или parquet то, чего в кэше нет."""
    # Клиентские срезы AUSP по ATINN. Материал и cooler — отдельные таблицы, сюда не смешиваются.
    AUSP_DERIVED_NAMES = ('AUSP_143', 'AUSP_601', 'AUSP_148', 'AUSP_151')
    AUSP_ATINN_TO_COLUMN = {'143': 'CCAF', '601': 'RED_OUTLET', '148': 'ZGLOBAL_CUSTOMER', '151': 'ZTRADE_NAME'}
    AUSP_EQUIPMENT_TABLE = 'AUSP_EQUIPMENT'
    AUSP_MATERIAL_TABLE = 'AUSP_MATERIAL'
    AUSP_EQUIPMENT_ATINN = frozenset({'24', '27', '30', '52'})
    AUSP_CUSTOMER_SLICES = frozenset({'AUSP_143', 'AUSP_148', 'AUSP_151', 'AUSP_601'})
    # физические имена в SQLite (полный + обрезанные / сокращения)
    AUSP_EQUIPMENT_PHYSICAL_ALIASES = (
        'AUSP_EQUIPMENT',
        'AUSP_EQUIPMEN',
        'AUSP_EQUIPME',
        'AUSP_EQUIPM',
        'AUSP_EQUIP',
        'AUSP_EQPMNT',
        'AUSP_EQ',
    )
    DFKKBPTAXNUM_TABLES = ('DFKKBPTAXNUM1', 'DFKKBPTAXNUM2', 'DFKKBPTAXNUM3', 'DFKKBPTAXNUM4', 'DFKKBPTAXNUM5', 'DFKKBPTAXNUM6')
    TABLES_UNIQUE_PARTNER = ('ZBUT0000P3VVI9', 'ZBUT0000P', 'ZBUT0000P3VV19')
    TABLE_NAME_ALIASES = {
        '/LOT/GC_ADR': 'LOTGC_ADR',
        'ZBUT0000P3VVI9': 'ZBUT0000P3VVI9_CRM',
        'AUSP_EQUIPMENT': 'AUSP_EQUIPMEN',
        'TJ30T': 'TJ30J',
    }
    TJ30T_TABLE = 'TJ30T'
    TJ30T_PHYSICAL_ALIASES = (
        'TJ30T',
        'TJ30J',
        'TJ30',
        'T30T',
        'TJ30_T',
    )
    AUSP_LOAD_NAME = 'AUSP'
    # drop_duplicates на load для таблиц больше порога — дорого и редко нужно (есть спец. дедуп)
    DROP_DUPES_MAX_ROWS = 500_000
    LOAD_THREAD_WORKERS = 4

    def __init__(self, db_path, *, use_parquet_cache: bool=True, rebuild_parquet_cache: bool=False, load_profile: str='customer'):
        self.db_path = db_path
        self.load_profile = str(load_profile or 'customer').strip().lower()
        self.data_cache = {}
        self.reference_cache = {}
        self._unique_partner_count = {}
        # Parquet — кэш чтения SQLite. Пересборка только при rebuild_parquet_cache.
        self.use_parquet_cache = bool(use_parquet_cache)
        self.rebuild_parquet_cache = bool(rebuild_parquet_cache)
        self.progress_hook = None
        self._parquet_engine = self._detect_parquet_engine()
        if self.use_parquet_cache and not self._parquet_engine:
            print(f'   {_term("WARNING")} Parquet-кэш выключен: установите pyarrow (pip install pyarrow)')
            self.use_parquet_cache = False
        self._ensure_db_integrity()
        if self.use_parquet_cache:
            os.makedirs(self._parquet_cache_dir(), exist_ok=True)
            print(f'   {_term("INFO")} Parquet-кэш: {self._parquet_cache_dir()} (engine={self._parquet_engine}'
                  f'{", REBUILD" if self.rebuild_parquet_cache else ""})')

    @staticmethod
    def _detect_parquet_engine():
        try:
            import pyarrow  # noqa: F401
            return 'pyarrow'
        except ImportError:
            try:
                import fastparquet  # noqa: F401
                return 'fastparquet'
            except ImportError:
                return None

    def _parquet_cache_dir(self) -> str:
        root = find_dq_project_root(__file__)
        stem = os.path.splitext(os.path.basename(self.db_path or 'db'))[0] or 'db'
        # безопасное имя каталога
        stem = re.sub(r'[^\w.\-]+', '_', stem)
        return os.path.join(root, 'cache', 'parquet', stem)

    def _parquet_path_for_table(self, table_name: str) -> str:
        safe = re.sub(r'[^\w.\-]+', '_', str(table_name or 'table'))
        return os.path.join(self._parquet_cache_dir(), f'{safe}.parquet')

    def _db_fingerprint(self) -> tuple:
        try:
            st = os.stat(self.db_path)
            return (int(st.st_mtime_ns), int(st.st_size))
        except OSError:
            return (0, 0)

    def _fingerprint_path(self, parquet_path: str) -> str:
        return f'{parquet_path}.fingerprint'

    def _read_saved_fingerprint(self, parquet_path: str):
        try:
            text = open(self._fingerprint_path(parquet_path), encoding='utf-8').read().split()
            if len(text) != 2:
                return None
            return (int(text[0]), int(text[1]))
        except (OSError, ValueError):
            return None

    def _write_saved_fingerprint(self, parquet_path: str):
        mtime_ns, size = self._db_fingerprint()
        with open(self._fingerprint_path(parquet_path), 'w', encoding='utf-8') as handle:
            handle.write(f'{mtime_ns} {size}\n')

    def _parquet_is_fresh(self, parquet_path: str) -> bool:
        if self.rebuild_parquet_cache or not self.use_parquet_cache:
            return False
        if not parquet_path or not os.path.isfile(parquet_path):
            return False
        saved = self._read_saved_fingerprint(parquet_path)
        current = self._db_fingerprint()
        if saved != current:
            print(
                f'   {_term("INFO")} parquet не от этой базы '
                f'(файл {os.path.basename(parquet_path)}), читаем SQLite'
            )
            return False
        return True

    def _try_load_parquet(self, table_name: str):
        if not self.use_parquet_cache or not self._parquet_engine:
            return None
        path = self._parquet_path_for_table(table_name)
        if not self._parquet_is_fresh(path):
            return None
        t0 = datetime.now()
        try:
            df = pd.read_parquet(path, engine=self._parquet_engine)
            # пустой parquet не блокируем SQLite (часто после пустой первичной загрузки)
            if df is None or len(df) == 0:
                print(f'   {_term("INFO")} {table_name}: parquet cache пуст — читаем SQLite')
                return None
            dt = (datetime.now() - t0).total_seconds()
            print(f'   {_term("INFO")} {table_name}: parquet cache hit ({len(df):,} строк, {dt:.1f}с) → {os.path.basename(path)}')
            return df
        except Exception as e:
            print(f'   {_term("WARNING")} {table_name}: parquet read failed ({e}), fallback SQLite')
            return None

    def _unique_parquet_columns(self, columns):
        seen = {}
        names = []
        for col in columns:
            name = str(col)
            count = seen.get(name, 0)
            seen[name] = count + 1
            names.append(name if count == 0 else f'{name}_{count}')
        return names

    def _parquet_text_series(self, series: pd.Series) -> pd.Series:
        def conv(value):
            if value is None:
                return None
            try:
                if pd.isna(value):
                    return None
            except (TypeError, ValueError):
                pass
            return str(value)
        return series.map(conv)

    def _object_series_needs_text(self, series: pd.Series) -> bool:
        kind = pd.api.types.infer_dtype(series, skipna=True)
        return kind not in {
            'empty',
            'string',
            'bytes',
            'integer',
            'floating',
            'boolean',
            'mixed-integer-float',
        }

    def _prepare_parquet_frame(self, df: pd.DataFrame, *, force_text: bool=False) -> pd.DataFrame:
        out = df.copy()
        out.columns = self._unique_parquet_columns(out.columns)
        for col in out.columns:
            series = out[col]
            dtype_name = str(series.dtype)
            if dtype_name == 'category':
                series = series.astype(object)
                out[col] = series
                dtype_name = 'object'
            if dtype_name != 'object':
                continue
            if force_text or self._object_series_needs_text(series):
                out[col] = self._parquet_text_series(series)
        return out

    def _write_parquet_file(self, path: str, df: pd.DataFrame, engine: str) -> None:
        df.to_parquet(path, engine=engine, index=False)

    def _save_parquet(self, table_name: str, df: pd.DataFrame):
        if not self.use_parquet_cache or not self._parquet_engine or df is None:
            return
        path = self._parquet_path_for_table(table_name)
        t0 = datetime.now()
        last_error = None
        engines = [self._parquet_engine]
        if self._parquet_engine != 'fastparquet':
            try:
                import fastparquet  # noqa: F401
                engines.append('fastparquet')
            except ImportError:
                pass
        for force_text in (False, True):
            try:
                out = self._prepare_parquet_frame(df, force_text=force_text)
            except Exception as e:
                last_error = e
                continue
            for engine in engines:
                try:
                    os.makedirs(self._parquet_cache_dir(), exist_ok=True)
                    self._write_parquet_file(path, out, engine)
                    self._write_saved_fingerprint(path)
                    dt = (datetime.now() - t0).total_seconds()
                    size_mb = os.path.getsize(path) / (1024 * 1024)
                    print(f'   {_term("SAVE")} {table_name}: parquet cache write {size_mb:.1f} MB in {dt:.1f}с')
                    return
                except Exception as e:
                    last_error = e
        print(f'   {_term("WARNING")} {table_name}: parquet write failed: {last_error}')

    def _postprocess_loaded_df(self, df, table_name, actual_name=None):
        if df is None:
            return None
        label = actual_name or table_name
        if len(df) > 0:
            df = self._optimize_dataframe(df)
        if len(df) > 0:
            if len(df) <= self.DROP_DUPES_MAX_ROWS:
                before = len(df)
                df = df.drop_duplicates()
                if len(df) < before:
                    print(f'   {_term("INFO")} {table_name}: удалено дубликатов {before - len(df):,} (осталось {len(df):,})', flush=True)
            else:
                print(f'   {_term("INFO")} {table_name}: drop_duplicates пропущен (>{self.DROP_DUPES_MAX_ROWS:,} строк)', flush=True)
        if df is not None and len(df) > 0 and (str(table_name).strip().upper() == 'ADRC'):
            df = self._apply_adrc_reserved_filter(df, table_name)
        if df is not None and len(df) > 0:
            df = self._drop_fully_empty_rows(df, log_label=label)
        if df is not None and len(df.columns):
            from utils.sap_fixed_headers import apply_fixed_sap_header
            df = apply_fixed_sap_header(df, table_name)
        return df

    def _ensure_db_integrity(self):
        """Проверка целостности. НЕ переименовывает и НЕ создаёт пустую БД автоматически."""
        try:
            if not self.db_path:
                return
            if not os.path.exists(self.db_path):
                return
            size = os.path.getsize(self.db_path)
            if size == 0:
                print(f'   [ERROR] БД пустая (0 байт): {self.db_path}')
                print('   [ERROR] Ищите рядом бэкап: *.db.corrupted_YYYYMMDD_HHMMSS и восстановите (переименуйте обратно).')
                return
            conn = connect_sqlite(self.db_path)
            try:
                row = conn.execute('PRAGMA quick_check(1);').fetchone()
                res = row[0] if row else None
            finally:
                conn.close()
            if res and str(res).strip().lower() != 'ok':
                print(f'   [ERROR] БД не прошла PRAGMA quick_check: {res}')
                print(f'   [ERROR] Файл НЕ трогаем: {self.db_path}')
                print('   [ERROR] Проверьте *.corrupted_* рядом, DB Browser / .dump, не запускайте загрузчик поверх.')
        except Exception as e:
            print(f'   [WARN] Не удалось проверить целостность БД: {e}')
            return

    def _normalize_atinn_value(self, value):
        if value is None or (isinstance(value, float) and pd.isna(value)):
            return ''
        s = str(value).strip()
        try:
            return str(int(float(s)))
        except (ValueError, TypeError):
            return re.sub('\\.0+$', '', s) if s else ''

    def _find_ausp_columns(self, columns):
        cols = [c for c in columns if c is not None]
        atinn_col = atwrt_col = None
        for c in cols:
            raw = re.sub('[^A-Za-z0-9]', '', str(c).upper())
            if raw == 'ATINN':
                atinn_col = c
            if raw == 'ATWRT':
                atwrt_col = c
        if not atinn_col:
            for c in cols:
                if 'ATINN' in str(c).upper():
                    atinn_col = c
                    break
        if not atwrt_col:
            for c in cols:
                if 'ATWRT' in str(c).upper():
                    atwrt_col = c
                    break
        if not atinn_col and len(cols) == 39:
            atinn_col = cols[2]
        elif not atinn_col and len(cols) >= 2:
            atinn_col = cols[1]
        if not atwrt_col and len(cols) == 39:
            atwrt_col = cols[7]
        elif not atwrt_col and len(cols) >= 3:
            atwrt_col = cols[2]
        return (atinn_col, atwrt_col)

    def _get_ausp_cache_key(self):
        for k in self.data_cache:
            if str(k).strip().upper() == 'AUSP':
                return k
        return None

    def _ausp_equipment_alias_set(self) -> set[str]:
        return {str(a).strip().upper() for a in self.AUSP_EQUIPMENT_PHYSICAL_ALIASES} | {self.AUSP_EQUIPMENT_TABLE}

    def _is_ausp_equipment_name(self, name) -> bool:
        u = str(name or '').strip().upper()
        if not u:
            return False
        if u in self._ausp_equipment_alias_set():
            return True
        canon = self.AUSP_EQUIPMENT_TABLE
        return bool(u.startswith('AUSP_EQUIP') and canon.startswith(u) and len(u) >= 8)

    def _find_ausp_equipment_physical(self, all_in_db=None):
        if all_in_db is None:
            all_in_db = self._get_all_table_names()
        by_upper = {str(t).strip().upper(): t for t in all_in_db}
        for alias in self.AUSP_EQUIPMENT_PHYSICAL_ALIASES:
            hit = by_upper.get(str(alias).strip().upper())
            if hit:
                return hit
        canon = self.AUSP_EQUIPMENT_TABLE
        best = None
        best_len = 0
        for t in all_in_db:
            tu = str(t).strip().upper()
            if tu and canon.startswith(tu) and tu.startswith('AUSP_EQU') and len(tu) >= 8:
                if len(tu) > best_len:
                    best = t
                    best_len = len(tu)
        return best

    def _is_tj30t_name(self, name) -> bool:
        u = str(name or '').strip().upper()
        return u in {a.upper() for a in self.TJ30T_PHYSICAL_ALIASES} or u == self.TJ30T_TABLE

    def _find_tj30t_physical(self, all_in_db=None):
        if all_in_db is None:
            all_in_db = self._get_all_table_names()
        by_upper = {str(t).strip().upper(): t for t in all_in_db}
        for alias in self.TJ30T_PHYSICAL_ALIASES:
            hit = by_upper.get(str(alias).strip().upper())
            if hit:
                return hit
        for t in all_in_db:
            tu = str(t).strip().upper()
            if tu.startswith('TJ30') and 'T' in tu[4:]:
                return t
        return None

    def _find_table_in_db(self, logical_name, all_in_db=None):
        if all_in_db is None:
            all_in_db = self._get_all_table_names()
        logical_upper = str(logical_name or '').strip().upper()
        if not logical_upper:
            return None
        for t in all_in_db:
            if str(t).strip().upper() == logical_upper:
                return t
        if self._is_ausp_equipment_name(logical_upper):
            found_eq = self._find_ausp_equipment_physical(all_in_db)
            if found_eq:
                return found_eq
        if self._is_tj30t_name(logical_upper) or logical_upper == self.TJ30T_TABLE:
            found_tj = self._find_tj30t_physical(all_in_db)
            if found_tj:
                return found_tj
        alias_physical = self.TABLE_NAME_ALIASES.get(logical_name) or self.TABLE_NAME_ALIASES.get(logical_upper)
        if alias_physical:
            want = str(alias_physical).strip().upper()
            for t in all_in_db:
                if str(t).strip().upper() == want:
                    return t
        for logical, physical in self.TABLE_NAME_ALIASES.items():
            if str(logical).strip().upper() == logical_upper:
                want = str(physical).strip().upper()
                for t in all_in_db:
                    if str(t).strip().upper() == want:
                        return t
        if logical_upper == 'ZBUT0000P3VVI9':
            for t in all_in_db:
                tu = str(t).strip().upper()
                if tu.startswith('ZBUT0000P3VVI9'):
                    return t
        compact = logical_upper.replace('_', '').replace(' ', '')
        if compact:
            for t in all_in_db:
                tu = str(t).strip().upper().replace('_', '').replace(' ', '')
                if tu == compact:
                    return t
        return None

    def _register_logical_table_aliases(self):
        for logical, physical in self.TABLE_NAME_ALIASES.items():
            if logical in self.data_cache:
                continue
            want = str(physical).strip().upper()
            for key, df in self.data_cache.items():
                if df is not None and str(key).strip().upper() == want:
                    self.data_cache[logical] = df
                    break
        if self.AUSP_EQUIPMENT_TABLE not in self.data_cache:
            for key, df in list(self.data_cache.items()):
                if df is not None and self._is_ausp_equipment_name(key):
                    self.data_cache[self.AUSP_EQUIPMENT_TABLE] = df
                    print(f'   {_term("INFO")} alias {key} → {self.AUSP_EQUIPMENT_TABLE} ({len(df):,} строк)')
                    break
        if self.TJ30T_TABLE not in self.data_cache:
            for key, df in list(self.data_cache.items()):
                if df is not None and self._is_tj30t_name(key):
                    self.data_cache[self.TJ30T_TABLE] = df
                    print(f'   {_term("INFO")} alias {key} → {self.TJ30T_TABLE} ({len(df):,} строк)')
                    break
        if 'ZBUT0000P3VVI9' not in self.data_cache:
            for key, df in self.data_cache.items():
                ku = str(key).strip().upper()
                if ku.startswith('ZBUT0000P3VVI9') and df is not None:
                    self.data_cache['ZBUT0000P3VVI9'] = df
                    break
        for logical in ('ZMDM_BP_CODE', 'ZMDM_PACK_CODE', 'AUSP', 'CABN', 'MARM'):
            if logical in self.data_cache and self.data_cache[logical] is not None and not getattr(self.data_cache[logical], 'empty', True):
                continue
            want = logical.replace('_', '').replace(' ', '')
            for key, df in self.data_cache.items():
                compact = str(key).strip().upper().replace('_', '').replace(' ', '')
                if compact == want and df is not None:
                    self.data_cache[logical] = df
                    break

    def _store_loaded_table(self, table_name, df):
        if df is None:
            return
        if str(table_name).strip().upper() == 'ADRC' and len(df) > 0:
            df = self._apply_adrc_reserved_filter(df, table_name)
        self.data_cache[table_name] = df
        for logical, physical in self.TABLE_NAME_ALIASES.items():
            if str(physical).strip().upper() == str(table_name).strip().upper():
                self.data_cache[logical] = df
        if self._is_ausp_equipment_name(table_name):
            self.data_cache[self.AUSP_EQUIPMENT_TABLE] = df
            if str(table_name).strip().upper() != self.AUSP_EQUIPMENT_TABLE:
                print(f'   {_term("INFO")} {table_name} зарегистрирована как {self.AUSP_EQUIPMENT_TABLE}')
        if self._is_tj30t_name(table_name):
            self.data_cache[self.TJ30T_TABLE] = df
            if str(table_name).strip().upper() != self.TJ30T_TABLE:
                print(f'   {_term("INFO")} {table_name} зарегистрирована как {self.TJ30T_TABLE}')

    def _collect_tables_to_load(self, table_names: list, add_reference_tables: bool=True):
        """Какие физические таблицы читать: запрошенные плюс те, без которых правила не посчитать."""
        if not table_names:
            return []
        all_in_db = self._get_all_table_names()
        to_load = set()
        for t in table_names:
            found = self._find_table_in_db(t, all_in_db)
            if found:
                to_load.add(found)
        if self._needs_ausp_load(table_names):
            ausp = self._find_table_in_db(self.AUSP_LOAD_NAME, all_in_db)
            if ausp:
                to_load.add(ausp)
            if self.load_profile != 'material':
                for derived in self.AUSP_DERIVED_NAMES:
                    found = self._find_table_in_db(derived, all_in_db)
                    if found:
                        to_load.add(found)
        # AUSP_EQUIPMENT: отдельная таблица; AUSP тоже грузим (fallback если equipment пуста)
        if self._needs_ausp_equipment_load(table_names):
            eq = self._find_table_in_db(self.AUSP_EQUIPMENT_TABLE, all_in_db)
            if eq:
                to_load.add(eq)
            ausp = self._find_table_in_db(self.AUSP_LOAD_NAME, all_in_db)
            if ausp:
                to_load.add(ausp)
        for logical in table_names:
            found = self._find_table_in_db(logical, all_in_db)
            if found:
                to_load.add(found)
        if set(table_names).intersection(set(self.DFKKBPTAXNUM_TABLES)) or any((str(t).strip().upper() == 'DFKKBPTAXNUM' for t in table_names)):
            dfkk_key = next((t for t in all_in_db if str(t).strip().upper() == 'DFKKBPTAXNUM'), None)
            if dfkk_key:
                to_load.add(dfkk_key)
        if add_reference_tables and self.load_profile != 'material':
            for ref in ('T005', 'ZW2_CMDEMAND', 'BUT020', 'KNVV'):
                match = self._find_table_in_db(ref, all_in_db)
                if match:
                    to_load.add(match)
        kna1_dependent = {
            'BUT0BK', 'BUT051', 'KNB1', 'KNVV', 'KNVP', 'KNVH', 'ADR2', 'ADR6', 'ADRC', 'BUT050', 'KNA1',
            'AUSP', 'AUSP_143', 'AUSP_601', 'AUSP_148', 'AUSP_151',
        }
        kna1_requested = any((str(t).strip().upper() == 'KNA1' for t in table_names))
        if self.load_profile != 'material' and (
            kna1_dependent.intersection({str(t).strip().upper() for t in table_names}) or kna1_requested
        ):
            match = self._find_table_in_db('KNA1', all_in_db)
            if match:
                to_load.add(match)
            ref_cmd = self._find_table_in_db('ZW2_CMDEMAND', all_in_db)
            if ref_cmd:
                to_load.add(ref_cmd)
        if kna1_requested:
            for ref in ('CDHDR', 'CDPOS'):
                match = next((t for t in all_in_db if str(t).strip().upper() == ref), None)
                if match:
                    to_load.add(match)
        # ADRC / ADR2 / ADR6 → BUT020 (Addr.No. → PARTNER)
        if any((str(t).strip().upper() in ('ADRC', 'ADR2', 'ADR6') for t in table_names)):
            if any((str(t).strip().upper() == 'ADRC' for t in table_names)):
                if not any((str(x).strip().upper() == 'ADRC' for x in to_load)):
                    match = next((x for x in all_in_db if str(x).strip().upper() == 'ADRC'), None)
                    if match:
                        to_load.add(match)
            for ref in ('BUT020', 'KNVV'):
                match = self._find_table_in_db(ref, all_in_db)
                if match:
                    to_load.add(match)
        # LOT_GC_ADR / LOTGC_ADR → нужен BUT020 + KNA1 (клиент по ADRNR)
        lot_names = {'/LOT/GC_ADR', 'LOTGC_ADR', 'LOT_GC_ADR'}
        if any((str(t).strip().upper().replace('/', '').replace('_', '') == 'LOTGCADR' or str(t).strip().upper() in lot_names for t in table_names)):
            for ref in ('BUT020', 'KNA1'):
                match = self._find_table_in_db(ref, all_in_db)
                if match:
                    to_load.add(match)
        # Customer AUSP → BUT000 + KNA1 (PARTNER_GUID → PARTNER → KTOKD/AUFSD)
        if self.load_profile != 'material' and self._needs_ausp_load(table_names):
            for ref in ('BUT000', 'KNA1'):
                match = self._find_table_in_db(ref, all_in_db)
                if match:
                    to_load.add(match)
        if self.load_profile == 'material':
            from utils.material_rule_evaluator import MATERIAL_BPP_AUSP_TABLE, is_material_bpp_ausp_table
            requested = {str(t).strip().upper() for t in table_names}
            bpp_requested = any(is_material_bpp_ausp_table(t) for t in requested)
            if requested & {'MARA', 'MAKT', 'MARC', 'MVKE', 'AUSP', 'AUSP_EQUIPMENT'} or bpp_requested:
                for ref in ('MARA', 'MAKT', 'MARM', 'CABN', 'ZMDM_BP_CODE', 'ZMDM_PACK_CODE', 'MVKE'):
                    match = self._find_table_in_db(ref, all_in_db)
                    if match:
                        to_load.add(match)
            if bpp_requested:
                match = self._find_table_in_db(MATERIAL_BPP_AUSP_TABLE, all_in_db)
                if match:
                    to_load.add(match)
                for ref in ('CABN', 'CAWN_M', 'CAWNT_M', 'ZMDM_BPP_CODET', 'ZMDM_BPP_CODE', 'CAWN', 'CAWNT', 'ZMDM_BP_CODE', 'ZMDM_PACK_CODE', 'MVKE'):
                    match = self._find_table_in_db(ref, all_in_db)
                    if match:
                        to_load.add(match)
            if requested & {'AUSP', 'AUSP_EQUIPMENT'} or any(
                str(t).strip().upper() == 'AUSP' or str(t).strip().upper().startswith('AUSP_')
                for t in requested
            ):
                for ref in ('CABN', 'CAWN_M', 'CAWNT_M', 'ZMDM_BPP_CODET', 'ZMDM_BPP_CODE', 'CAWN', 'CAWNT'):
                    match = self._find_table_in_db(ref, all_in_db)
                    if match:
                        to_load.add(match)
        eq_names = {'V_EQUI', 'JEST', 'AUSP_EQUIPMENT'}
        if self.load_profile != 'material' and (
            any(str(t).strip().upper() in eq_names for t in table_names) or self._needs_ausp_equipment_load(table_names)
        ):
            for ref in ('V_EQUI', 'JEST', 'AUSP_EQUIPMENT', 'TJ30T', 'INOB', 'KNA1', 'MAKT'):
                match = self._find_table_in_db(ref, all_in_db)
                if match:
                    to_load.add(match)
        return sorted(to_load)

    def _needs_ausp_load(self, table_names):
        if not table_names:
            return False
        ausp_derived = {str(x).strip().upper() for x in self.AUSP_DERIVED_NAMES}
        for t in table_names:
            tu = str(t or '').strip().upper()
            if tu == self.AUSP_LOAD_NAME or tu in ausp_derived:
                return True
        return False

    def _needs_ausp_equipment_load(self, table_names):
        if not table_names:
            return False
        for t in table_names:
            if str(t or '').strip().upper() == self.AUSP_EQUIPMENT_TABLE:
                return True
        return False

    def _finalize_load_postprocess(self):
        if self._get_dfkkbptaxnum_cache_key():
            self._build_dfkkbptaxnum_alias_tables()
        if self.load_profile != 'material':
            self._build_ausp_derived_tables()
            self._ensure_ausp_equipment_table()
        self._register_logical_table_aliases()
        for t in self.TABLES_UNIQUE_PARTNER:
            if t in self.data_cache:
                self._apply_unique_partner_dedup(t)
        self._optimize_dataframes()

    def _build_ausp_derived_tables(self):
        ausp_key = self._get_ausp_cache_key()
        if not ausp_key:
            return
        if all((d in self.data_cache for d in self.AUSP_DERIVED_NAMES)):
            return
        df = self.data_cache[ausp_key]
        if df is None or df.empty:
            return
        atinn_col, atwrt_col = self._find_ausp_columns(df.columns)
        if not atinn_col or not atwrt_col:
            print(f'   {_term("WARNING")} AUSP: колонки ATINN/ATWRT не найдены, производные таблицы не созданы')
            return
        total_ausp = len(df)
        atinn_normalized = df[atinn_col].apply(self._normalize_atinn_value)
        unique_atinn = sorted(set(atinn_normalized) - {''}, key=lambda x: (len(str(x)), str(x)))
        if unique_atinn:
            sample = ', '.join((str(v) for v in list(unique_atinn)[:15]))
            if len(unique_atinn) > 15:
                sample += f', ... (всего {len(unique_atinn)} значений)'
            print(f'   {_term("INFO")} AUSP: всего {total_ausp:,} строк, в колонке ATINN найдены значения: {sample}')
        for atinn_val, col_name in self.AUSP_ATINN_TO_COLUMN.items():
            derived_name = f'AUSP_{atinn_val}'
            if derived_name in self.data_cache:
                continue
            mask = atinn_normalized == atinn_val
            slice_df = df.loc[mask].copy()
            slice_df = slice_df.rename(columns={atwrt_col: col_name})
            self.data_cache[derived_name] = slice_df
            n = len(slice_df)
            if n > 0:
                print(f'   {_term("INFO")} AUSP: создана таблица {derived_name} (ATINN={atinn_val}, колонка {col_name}): {n:,} строк')
            else:
                print(f'   {_term("WARNING")} AUSP: таблица {derived_name} пуста (нет строк с ATINN={atinn_val}); ожидаемые ATINN: 143, 601, 148, 151')

    def _slice_ausp_equipment_from_customer_ausp(self):
        """Срез ATINN ∈ {24,27,30,52} из customer AUSP → DataFrame или None."""
        ausp_key = self._get_ausp_cache_key()
        if not ausp_key:
            return None
        df = self.data_cache.get(ausp_key)
        if df is None or df.empty:
            return None
        atinn_col, _atwrt = self._find_ausp_columns(df.columns)
        if not atinn_col:
            return None
        atinn_normalized = df[atinn_col].apply(self._normalize_atinn_value)
        mask = atinn_normalized.isin(self.AUSP_EQUIPMENT_ATINN)
        return df.loc[mask].copy()

    def _ensure_ausp_equipment_table(self):
        """Загрузить AUSP_EQUIPMENT из SQLite как обычную таблицу (без fallback из customer AUSP)."""
        def _cached_eq():
            for k in list(self.data_cache.keys()):
                if str(k).strip().upper() == self.AUSP_EQUIPMENT_TABLE:
                    return self.data_cache[k]
            return None

        df_eq = _cached_eq()
        if df_eq is not None and not df_eq.empty:
            self.data_cache[self.AUSP_EQUIPMENT_TABLE] = df_eq
            print(f'   {_term("INFO")} AUSP_EQUIPMENT: в RAM {len(df_eq):,} строк')
            return

        sqlite_n = self._sqlite_table_row_count(self.AUSP_EQUIPMENT_TABLE)
        if sqlite_n is None:
            print(
                f'   {_term("WARNING")} AUSP_EQUIPMENT нет в SQLite. '
                f'Загрузите пункт меню 6 (или 1 → AUSP_EQUIPMENT): db/AUSP_EQUIPMENT.xlsx / папка, либо AUSP.xlsx с ATINN 24/27/30/52'
            )
            if self.AUSP_EQUIPMENT_TABLE not in self.data_cache:
                self.data_cache[self.AUSP_EQUIPMENT_TABLE] = pd.DataFrame()
            return

        self.ensure_table_loaded(self.AUSP_EQUIPMENT_TABLE, reload_if_empty=True)
        df_eq = _cached_eq()
        if df_eq is not None and not df_eq.empty:
            self.data_cache[self.AUSP_EQUIPMENT_TABLE] = df_eq
            print(f'   {_term("INFO")} AUSP_EQUIPMENT: из SQLite {len(df_eq):,} строк (COUNT(*)={sqlite_n:,})')
            return

        if self.AUSP_EQUIPMENT_TABLE not in self.data_cache:
            self.data_cache[self.AUSP_EQUIPMENT_TABLE] = pd.DataFrame()
        print(
            f'   {_term("WARNING")} AUSP_EQUIPMENT в SQLite пуста (COUNT(*)={sqlite_n}). '
            f'Перезалейте дамп меню 1/3 (обычная таблица, не пункт 4 AUSP).'
        )

    def _is_ausp_classification_source_name(self, name) -> bool:
        from utils.material_rule_evaluator import is_material_bpp_ausp_table
        u = str(name or '').strip().upper()
        if not u or u == self.AUSP_MATERIAL_TABLE:
            return False
        if u in self.AUSP_CUSTOMER_SLICES:
            return False
        if self._is_ausp_equipment_name(u):
            return False
        return u == 'AUSP' or u.startswith('AUSP_') or is_material_bpp_ausp_table(u)

    def _filter_df_by_atinn(self, df, atinn_needed):
        if df is None or getattr(df, 'empty', True) or not atinn_needed:
            return pd.DataFrame()
        atinn_col, _atwrt = self._find_ausp_columns(df.columns)
        if not atinn_col:
            return pd.DataFrame()
        mask = df[atinn_col].map(self._normalize_atinn_value).isin(atinn_needed)
        if not bool(mask.any()):
            return pd.DataFrame()
        return df.loc[mask].copy()

    def _bpp_atinn_needed(self):
        try:
            from utils.material_rule_evaluator import resolve_bpp_atinn_codes
            codes, _src = resolve_bpp_atinn_codes(lambda n: self.get_table(n) if n != '__AUSP_TABLE_NAMES__' else [])
            return {str(c) for c in codes if c}
        except Exception:
            return {'829', '868'}

    def _sqlite_filter_ausp_atinn(self, table_name, atinn_needed):
        physical = self._find_table_in_db(table_name)
        if not physical:
            return pd.DataFrame()
        nums = []
        for raw in atinn_needed or []:
            try:
                nums.append(int(str(raw).strip()))
            except (TypeError, ValueError):
                continue
        if not nums:
            return pd.DataFrame()
        conn = connect_sqlite(self.db_path)
        try:
            cols = [r[1] for r in conn.execute(f'PRAGMA table_info("{physical}")').fetchall()]
            atinn_col = None
            for c in cols:
                key = re.sub('[^A-Za-z0-9]', '', str(c).upper())
                if key in {'ATINN', 'INTERNALCHARACTERISTIC', 'INTERNALCHAR', 'CHARACTERISTIC'}:
                    atinn_col = c
                    break
            if not atinn_col and len(cols) == 39:
                atinn_col = cols[2]
            if not atinn_col:
                return pd.DataFrame()
            in_list = ','.join(str(n) for n in sorted(set(nums)))
            sql = f'SELECT * FROM "{physical}" WHERE CAST("{atinn_col}" AS INTEGER) IN ({in_list})'
            df = pd.read_sql_query(sql, conn)
            if df is None or df.empty:
                return pd.DataFrame()
            print(f'   {_term("INFO")} AUSP_MATERIAL: {len(df):,} строк ATINN {{{in_list}}} из SQLite {physical}')
            return df
        except Exception as e:
            print(f'   {_term("WARNING")} AUSP_MATERIAL: SQLite {physical}: {e}')
            return pd.DataFrame()
        finally:
            conn.close()

    def get_or_build_ausp_material_bpp(self, atinn_needed=None):
        needed = {self._normalize_atinn_value(v) for v in (atinn_needed or ())}
        needed.discard('')
        if not needed:
            needed = self._bpp_atinn_needed()
        cached = self.data_cache.get(self.AUSP_MATERIAL_TABLE)
        if cached is not None and not cached.empty:
            sliced = self._filter_df_by_atinn(cached, needed)
            if sliced is not None and not sliced.empty:
                return sliced
        parts = []
        for key, df in list(self.data_cache.items()):
            if not self._is_ausp_classification_source_name(key):
                continue
            sl = self._filter_df_by_atinn(df, needed)
            if sl is not None and not sl.empty:
                parts.append(sl)
        if not parts:
            try:
                sqlite_names = self._get_all_table_names() or []
            except Exception:
                sqlite_names = []
            for t in sqlite_names:
                if not self._is_ausp_classification_source_name(t):
                    continue
                sl = self._sqlite_filter_ausp_atinn(t, needed)
                if sl is not None and not sl.empty:
                    parts.append(sl)
        if not parts:
            empty = pd.DataFrame()
            self.data_cache[self.AUSP_MATERIAL_TABLE] = empty
            return empty
        out = pd.concat(parts, ignore_index=True)
        self.data_cache[self.AUSP_MATERIAL_TABLE] = out
        print(f'   {_term("INFO")} AUSP_MATERIAL: {len(out):,} строк CCHBC_BPP ATINN={sorted(needed)}')
        return out

    def _material_ausp_atinn_needed(self):
        path = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), 'json files', 'ausp_cabn_filter.json')
        needed = set()
        try:
            with open(path, 'r', encoding='utf-8') as handle:
                data = json.load(handle)
            rows = data.get('rows', data if isinstance(data, list) else [])
            for row in rows:
                if not isinstance(row, dict):
                    continue
                for key in ('ATINN_CL1', 'ATINN_CL2', 'ATINN'):
                    raw = row.get(key)
                    if raw is None or str(raw).strip() == '':
                        continue
                    try:
                        needed.add(str(int(float(str(raw).strip()))))
                    except (TypeError, ValueError):
                        text = str(raw).strip().lstrip('0')
                        if text:
                            needed.add(text)
        except (OSError, ValueError, TypeError):
            needed = set()
        return needed or {'823', '825', '829', '841', '862', '864', '868', '877'}

    def get_or_build_material_ausp_slice(self):
        needed = self._material_ausp_atinn_needed()
        cached = self.data_cache.get('AUSP')
        if cached is not None and not cached.empty:
            sliced = self._filter_df_by_atinn(cached, needed)
            if sliced is not None and not sliced.empty:
                return sliced
        parts = []
        try:
            sqlite_names = self._get_all_table_names() or []
        except Exception:
            sqlite_names = []
        for table_name in sqlite_names:
            if not self._is_ausp_classification_source_name(table_name):
                continue
            sliced = self._sqlite_filter_ausp_atinn(table_name, needed)
            if sliced is not None and not sliced.empty:
                parts.append(sliced)
        if parts:
            out = pd.concat(parts, ignore_index=True)
            from utils.sap_fixed_headers import apply_fixed_sap_header
            out = apply_fixed_sap_header(out, 'AUSP')
            self.data_cache['AUSP'] = out
            print(f'   {_term("INFO")} AUSP: материальный срез {len(out):,} строк ATINN={sorted(needed)}')
            return out
        for table_name in list(sqlite_names) + ['AUSP', 'AUSP 829.861', 'AUSP_MATERIAL']:
            if table_name != 'AUSP_MATERIAL' and not self._is_ausp_classification_source_name(table_name) and str(table_name).strip().upper() != 'AUSP_MATERIAL':
                continue
            if not self.ensure_table_loaded(table_name, reload_if_empty=True):
                continue
            full = self.get_table(table_name)
            if full is not None and not full.empty:
                from utils.sap_fixed_headers import apply_fixed_sap_header
                full = apply_fixed_sap_header(full, 'AUSP')
            sliced = self._filter_df_by_atinn(full, needed)
            if sliced is not None and not sliced.empty:
                parts.append(sliced)
        if not parts:
            return pd.DataFrame()
        out = pd.concat(parts, ignore_index=True)
        self.data_cache['AUSP'] = out
        print(f'   {_term("INFO")} AUSP: после чтения оставлен срез {len(out):,} строк')
        return out

    def _get_dfkkbptaxnum_taxtype_column(self, df):
        if df is None or df.empty or (not hasattr(df, 'columns')):
            return None
        cols = list(df.columns)
        for root in [os.path.dirname(os.path.dirname(os.path.abspath(__file__))) if __file__ else None, os.getcwd()]:
            if not root:
                continue
            for sub in ('json files', 'config'):
                path = os.path.join(root, sub, 'conf_dfkkbptaxnum.json')
                path = os.path.abspath(path)
                if os.path.isfile(path):
                    try:
                        with open(path, 'r', encoding='utf-8') as f:
                            cfg = json.load(f)
                        for key in ('taxtype_column', 'taxtype_column_name'):
                            col = cfg.get(key)
                            if col and isinstance(col, str) and col.strip():
                                col = col.strip()
                                if col in cols:
                                    return col
                                for c in cols:
                                    if str(c).strip().upper() == col.upper():
                                        return c
                        for c in cfg.get('taxtype_column_alternatives') or []:
                            if c and isinstance(c, str) and c.strip() and (c.strip() in cols):
                                return c.strip()
                    except Exception:
                        pass
        allowed = {1, 2, 3, 4, 5, 6}
        for col in cols:
            try:
                ser = df[col].dropna().astype(str).str.strip()
                nums = pd.to_numeric(ser, errors='coerce').dropna()
                if len(nums) == 0:
                    continue
                uniq = set((int(x) for x in nums.unique() if x == int(x)))
                if uniq and uniq <= allowed:
                    return col
            except Exception:
                continue
        for col in cols:
            cu = str(col).upper().replace(' ', '').replace('_', '')
            if cu in ('TAXTYPE', 'TAXTYP', 'TAXNUMTYPE', 'TYPE') or 'TAXTYPE' in cu or 'TAXTYP' in cu:
                return col
        return None

    def _get_dfkkbptaxnum_cache_key(self):
        for k in self.data_cache:
            if str(k).strip().upper() == 'DFKKBPTAXNUM':
                return k
        return None

    def _build_dfkkbptaxnum_alias_tables(self):
        cache_key = self._get_dfkkbptaxnum_cache_key()
        if not cache_key:
            return
        df = self.data_cache[cache_key]
        if df is None or df.empty:
            for name in self.DFKKBPTAXNUM_TABLES:
                self.data_cache[name] = df
            return
        type_col = self._get_dfkkbptaxnum_taxtype_column(df)
        if not type_col or type_col not in df.columns:
            print(f'   {_term("WARNING")} DFKKBPTAXNUM: колонка типа не найдена — постоянные таблицы не созданы. Укажите taxtype_column в conf_dfkkbptaxnum.json. Колонки: {list(df.columns)[:20]}')
            for name in self.DFKKBPTAXNUM_TABLES:
                self.data_cache[name] = df
            return
        total = len(df)
        try:
            conn = connect_sqlite(self.db_path)
            for table_name in self.DFKKBPTAXNUM_TABLES:
                m = re.match('DFKKBPTAXNUM(\\d)$', table_name, re.I)
                if not m:
                    self.data_cache[table_name] = df
                    continue
                typ = int(m.group(1))
                type_ser = df[type_col].astype(str).str.strip()
                numeric_type = pd.to_numeric(type_ser, errors='coerce')
                mask = (numeric_type == typ) | (type_ser == str(typ)) | (type_ser.str.upper() == f'RU{typ}')
                slice_df = df.loc[mask].copy()
                n = len(slice_df)
                slice_df.to_sql(table_name, conn, if_exists='replace', index=False)
                self.data_cache[table_name] = slice_df
                if n != total and n > 0:
                    print(f'   {_term("INFO")} DFKKBPTAXNUM: постоянная таблица {table_name} — {n:,} строк (taxtype={typ}), всего в исходной: {total:,}')
            conn.close()
            print(f'   {_term("INFO")} DFKKBPTAXNUM: созданы постоянные таблицы DFKKBPTAXNUM1..6 по полю taxtype, «Всего записей» — по каждой отдельно')
        except Exception as e:
            print(f'   {_term("WARNING")} DFKKBPTAXNUM: не удалось записать постоянные таблицы в БД: {e}')
            for table_name in self.DFKKBPTAXNUM_TABLES:
                m = re.match('DFKKBPTAXNUM(\\d)$', table_name, re.I)
                if m:
                    typ = int(m.group(1))
                    type_ser = df[type_col].astype(str).str.strip()
                    numeric_type = pd.to_numeric(type_ser, errors='coerce')
                    mask = (numeric_type == typ) | (type_ser == str(typ)) | (type_ser.str.upper() == f'RU{typ}')
                    self.data_cache[table_name] = df.loc[mask].copy()
                else:
                    self.data_cache[table_name] = df

    def _load_partner_column_config(self, table_name):
        if table_name not in self.TABLES_UNIQUE_PARTNER:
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

    def _find_partner_column_for_dedup(self, table_name, df):
        if df is None or df.empty or table_name not in self.TABLES_UNIQUE_PARTNER:
            return None
        cols = list(df.columns)
        config_col = self._load_partner_column_config(table_name)
        if config_col:
            for c in cols:
                if str(c).strip().upper() == config_col.strip().upper():
                    return c
            if config_col in cols:
                return config_col
        col_upper = {str(c).strip().upper(): c for c in cols}
        for name in ('PARTNER', 'PARTNERS', 'PARTNER_ID', 'KUNNR', 'BP', 'CUSTOMER', 'CLIENT'):
            if name in col_upper:
                return col_upper[name]
        for cu, col in col_upper.items():
            if 'PARTNER' in cu or 'KUNNR' in cu or cu == 'BP':
                return col
        return None

    def _apply_unique_partner_dedup(self, table_name):
        if table_name not in self.TABLES_UNIQUE_PARTNER or table_name not in self.data_cache:
            return
        df = self.data_cache[table_name]
        if df is None or df.empty:
            return
        partner_col = self._find_partner_column_for_dedup(table_name, df)
        if not partner_col:
            print(f'   {_term("WARNING")} {table_name}: колонка PARTNER не найдена — таблица партнёров не создана. Укажите partner_column в conf_zbut0000p_partner.json. Колонки: {list(df.columns)[:25]}')
            return
        before = len(df)
        df_unique = df.drop_duplicates(subset=[partner_col], keep='first').copy()
        n_after = len(df_unique)
        partners_table_name = f'{table_name}_partners'
        try:
            conn = connect_sqlite(self.db_path)
            df_unique.to_sql(partners_table_name, conn, if_exists='replace', index=False)
            conn.close()
            self._unique_partner_count[table_name] = n_after
            if before > n_after:
                print(f'   {_term("INFO")} {table_name}: создана таблица {partners_table_name} для колонки «Всего записей»: {n_after:,} кастомеров (в сырых данных {before:,} строк, дубли по торговым точкам не считаются)')
            else:
                print(f'   {_term("INFO")} {table_name}: создана таблица {partners_table_name}: {n_after:,} кастомеров (дублей не было)')
        except Exception as e:
            print(f'   {_term("WARNING")} {table_name}: не удалось создать таблицу {partners_table_name}: {e}')

    def get_unique_partner_count(self, table_name):
        return self._unique_partner_count.get(table_name)

    def _get_all_table_names(self):
        conn = connect_sqlite(self.db_path)
        cursor = conn.cursor()
        cursor.execute("SELECT name FROM sqlite_master WHERE type='table' AND name NOT LIKE 'sqlite_%'")
        names = [row[0] for row in cursor.fetchall()]
        conn.close()
        return names

    def db_has_table(self, table_name) -> bool:
        """True if physical table exists in SQLite (not RAM cache)."""
        return self._find_table_in_db(table_name) is not None

    def ensure_table_loaded(self, table_name, *, reload_if_empty: bool=False) -> bool:
        """Load table into RAM if missing from cache but present in SQLite. Returns True if in cache after."""
        if self.table_exists(table_name):
            df = self.get_table(table_name)
            if df is not None and not df.empty:
                return True
            if not reload_if_empty:
                return True
            print(f'   {_term("INFO")} {table_name}: в RAM пусто — перечитываем из SQLite')
        found = self._find_table_in_db(table_name)
        if not found:
            return False
        print(f'   {_term("INFO")} Догрузка из SQLite: {found} (запрошено как {table_name})')
        df = self._load_single_table(found)
        if df is None:
            return False
        self._store_loaded_table(found, df)
        if str(found).strip().upper() != str(table_name or '').strip().upper():
            self.data_cache[table_name] = df
        return self.table_exists(table_name)

    def _sqlite_table_row_count(self, table_name) -> int | None:
        found = self._find_table_in_db(table_name)
        if not found:
            return None
        try:
            conn = connect_sqlite(self.db_path)
            try:
                row = conn.execute(f'SELECT COUNT(*) FROM "{found}"').fetchone()
                return int(row[0]) if row else 0
            finally:
                conn.close()
        except Exception:
            return None

    def load_selected_tables_to_ram(self, table_names: list, add_reference_tables: bool=True):
        """Читает перечисленные таблицы в память и вместе с ними связанные, например BUT020 и KNVV для ADR2."""
        if not table_names:
            self.load_all_data_to_ram()
            return
        to_load = self._collect_tables_to_load(table_names, add_reference_tables)
        if not to_load:
            suffix = '...' if len(table_names) > 10 else ''
            print(f'{_term("WARNING")} Нет таблиц для загрузки (проверьте имена). Запрошено: {table_names[:10]}{suffix}')
            return
        print(f'{_term("ROCKET")} ЗАГРУЗКА В ОЗУ: {len(to_load)} таблиц')
        loaded_count = 0
        workers = min(self.LOAD_THREAD_WORKERS, max(1, len(to_load)))
        with ThreadPoolExecutor(max_workers=workers) as executor:
            futures = {t: executor.submit(self._load_single_table, t) for t in to_load}
            for table_name in to_load:
                try:
                    print(f'   [Ожидание] {table_name}...', end=' ', flush=True)
                    df = futures[table_name].result()
                    print(f'готово', flush=True)
                    loaded_count += 1
                    if df is not None:
                        self._store_loaded_table(table_name, df)
                        mem = df.memory_usage(deep=True).sum() / 1024 / 1024
                        n = len(df)
                        sym = _term("SUCCESS") if n > 0 else _term("WARNING")
                        print(f'   [{loaded_count}/{len(to_load)}] {sym} {table_name}: {n:,} строк, {mem:.1f} MB')
                    else:
                        print(f'   [{loaded_count}/{len(to_load)}] {_term("ERROR")} {table_name}: ошибка загрузки')
                    _notify_load_progress(self, loaded_count, len(to_load), table_name)
                except Exception as e:
                    loaded_count += 1
                    print(f'ошибка', flush=True)
                    print(f'   [{loaded_count}/{len(to_load)}] {_term("ERROR")} {table_name}: {e}')
                    _notify_load_progress(self, loaded_count, len(to_load), table_name)
        print(f'   {_term("INFO")} Постобработка (DFKKBPTAXNUM, AUSP, алиасы таблиц, дедупликация партнёров)...')
        self._finalize_load_postprocess()
        _notify_load_progress(self, len(to_load), len(to_load), 'постобработка')
        total_rows = sum((len(df) for df in self.data_cache.values()))
        total_memory = self.get_memory_usage()
        print(f'{_term("CHECKMARK")} ЗАГРУЗКА ЗАВЕРШЕНА!')
        print(f'   {_term("CHART_UP")} Строк в памяти: {total_rows:,}, память: {total_memory:.1f} MB')

    def load_all_data_to_ram(self):
        """Читает все таблицы базы в память."""
        print(f'{_term("ROCKET")} ЗАГРУЗКА ВСЕХ ДАННЫХ В ОЗУ...')
        all_tables = self._get_all_table_names()
        print(f'{_term("INFO")} Найдено таблиц: {len(all_tables)}')
        loaded_count = 0
        workers = min(self.LOAD_THREAD_WORKERS, max(1, len(all_tables)))
        with ThreadPoolExecutor(max_workers=workers) as executor:
            futures = {}
            for table_name in all_tables:
                future = executor.submit(self._load_single_table, table_name)
                futures[table_name] = future
            for table_name, future in futures.items():
                try:
                    print(f'   [Ожидание] {table_name}...', end=' ', flush=True)
                    df = future.result()
                    print(f'готово', flush=True)
                    loaded_count += 1
                    if df is not None:
                        self._store_loaded_table(table_name, df)
                        memory_usage = df.memory_usage(deep=True).sum() / 1024 / 1024
                        row_count = len(df)
                        if row_count > 0:
                            print(f'   [{loaded_count}/{len(all_tables)}] {_term("SUCCESS")} {table_name}: {row_count:,} строк, {memory_usage:.1f} MB')
                        else:
                            print(f'   [{loaded_count}/{len(all_tables)}] {_term("WARNING")} {table_name}: таблица пустая')
                    _notify_load_progress(self, loaded_count, len(all_tables), table_name)
                except Exception as e:
                    loaded_count += 1
                    print(f'ошибка', flush=True)
                    print(f'   [{loaded_count}/{len(all_tables)}] {_term("ERROR")} {table_name}: ошибка загрузки - {e}')
                    _notify_load_progress(self, loaded_count, len(all_tables), table_name)
        print(f'   {_term("INFO")} Все таблицы загружены. Постобработка...')
        self._finalize_load_postprocess()
        _notify_load_progress(self, len(all_tables), len(all_tables), 'постобработка')
        total_rows = sum((len(df) for df in self.data_cache.values()))
        total_memory = self.get_memory_usage()
        print(f'{_term("CHECKMARK")} ЗАГРУЗКА ЗАВЕРШЕНА!')
        print(f'   {_term("CHART_UP")} Всего строк: {total_rows:,}')
        print(f'   {_term("CHART_UP")} Использовано памяти: {total_memory:.1f} MB')

    def _resolve_table_name(self, conn, table_name):
        cursor = conn.cursor()
        cursor.execute("SELECT name FROM sqlite_master WHERE type='table' AND name NOT LIKE 'sqlite_%'")
        rows = cursor.fetchall()
        all_names = [name for name, in rows]
        found = self._find_table_in_db(table_name, all_names)
        if found:
            return found
        name_to_resolve = self.TABLE_NAME_ALIASES.get(table_name, table_name)
        want_upper = str(name_to_resolve).strip().upper()
        for name in all_names:
            if name and str(name).strip().upper() == want_upper:
                return name
        return table_name

    def _load_single_table(self, table_name):
        """Load table: parquet cache hit → else one-shot SQLite SELECT * (no COUNT/OFFSET)."""
        try:
            cached = self._try_load_parquet(table_name)
            if cached is not None:
                return self._filters_after_parquet(cached, table_name)

            t0 = datetime.now()
            actual_name = table_name
            conn = connect_sqlite(self.db_path, for_bulk_read=True)
            try:
                actual_name = self._resolve_table_name(conn, table_name)
                if str(actual_name) != str(table_name):
                    cached = self._try_load_parquet(actual_name)
                    if cached is not None:
                        return self._filters_after_parquet(cached, table_name)
                escaped_table_name = f'"{actual_name}"'
                df = pd.read_sql_query(f'SELECT * FROM {escaped_table_name}', conn)
            finally:
                conn.close()
            dt = (datetime.now() - t0).total_seconds()
            print(f'   {_term("INFO")} {table_name}: SQLite read {len(df):,} строк за {dt:.1f}с')
            df = self._postprocess_loaded_df(df, table_name, actual_name=actual_name)
            if df is not None and len(df) > 0:
                self._save_parquet(actual_name, df)
                if str(actual_name) != str(table_name):
                    self._save_parquet(table_name, df)
            return df
        except Exception as e:
            print(f'   {_term("ERROR")} Ошибка загрузки {table_name}: {e}')
            return None

    def _filters_after_parquet(self, df, table_name):
        if df is None:
            return None
        out = df
        if len(out) > 0 and str(table_name).strip().upper() == 'ADRC':
            out = self._apply_adrc_reserved_filter(out, table_name)
        if out is not None and len(out) > 0:
            out = self._drop_fully_empty_rows(out, log_label=table_name)
        if out is not None and len(getattr(out, 'columns', [])) > 0:
            from utils.sap_fixed_headers import apply_fixed_sap_header
            out = apply_fixed_sap_header(out, table_name)
        return out

    def _apply_adrc_reserved_filter(self, df, table_name='ADRC'):
        name1_col = None
        for c in df.columns:
            if str(c).strip().upper() == 'NAME1':
                name1_col = c
                break
        if name1_col is None:
            for c in df.columns:
                if 'NAME' in str(c).upper() and '1' in str(c):
                    name1_col = c
                    break
        if name1_col is None:
            best_col, best_count = (None, 0)
            for c in df.columns:
                try:
                    cnt = (df[c].astype(str).str.strip().str.upper() == 'RESERVED').sum()
                    if cnt > best_count:
                        best_count = cnt
                        best_col = c
                except Exception:
                    pass
            if best_col and best_count > 0:
                name1_col = best_col
        if name1_col is None or name1_col not in df.columns:
            return df
        before = len(df)
        val_str = df[name1_col].astype(str).str.strip().str.upper()
        df = df[val_str != 'RESERVED'].copy()
        dropped = before - len(df)
        if dropped > 0:
            print(f'   {_term("INFO")} ADRC: исключены строки NAME1=RESERVED: {dropped:,} (в кэше {len(df):,})', flush=True)
        return df

    def _drop_fully_empty_rows(self, df, log_label: str | None=None):
        if df is None or len(df) == 0 or df.shape[1] == 0:
            return df
        mask = fully_empty_rows_mask(df)
        n = int(mask.sum())
        if n <= 0:
            return df
        label = log_label or 'таблица'
        print(f'   {_term("INFO")} {label}: исключено полностью пустых строк: {n:,} (осталось {len(df) - n:,})', flush=True)
        return df.loc[~mask].copy()

    @staticmethod
    def _downcast_numeric(series, *, kind: str='float'):
        try:
            coerced = pd.to_numeric(series, errors='coerce')
            if kind == 'integer':
                if coerced.isna().any():
                    return pd.to_numeric(coerced, downcast='float')
                return pd.to_numeric(coerced, downcast='integer')
            return pd.to_numeric(coerced, downcast='float')
        except (ValueError, TypeError):
            return series

    def _concat_dataframe_chunks(self, chunks):
        """Склеить чанки SQL без FutureWarning из-за all-NA колонок между чанками."""
        if not chunks:
            return pd.DataFrame()
        parts = [c for c in chunks if c is not None and len(c) > 0]
        if not parts:
            return pd.DataFrame()
        if len(parts) == 1:
            return parts[0].copy()
        columns = list(dict.fromkeys((col for df in parts for col in df.columns)))
        aligned = [df.reindex(columns=columns) for df in parts]
        for col in columns:
            if any((part[col].isna().all() for part in aligned)):
                aligned = [part.assign(**{col: part[col].astype(object)}) for part in aligned]
        return pd.concat(aligned, ignore_index=True)

    def _optimize_dataframe(self, df):
        if len(df) == 0:
            return df
        import gc
        for col in df.columns:
            col_type = df[col].dtype
            if col_type in ['int64', 'int32']:
                ser = df[col]
                if ser.notna().all():
                    df[col] = self._downcast_numeric(ser, kind='integer')
            elif col_type in ['float64', 'float32']:
                df[col] = self._downcast_numeric(df[col], kind='float')
            elif col_type == 'object':
                unique_ratio = df[col].nunique() / len(df)
                if unique_ratio < 0.5:
                    try:
                        df[col] = df[col].astype('category')
                    except Exception:
                        pass
                elif df[col].dtype == 'object':
                    try:
                        numeric = pd.to_numeric(df[col], errors='coerce')
                        filled = numeric.notna().sum() / len(df)
                        if filled > 0.9:
                            if numeric.isna().any():
                                df[col] = pd.to_numeric(numeric, downcast='float')
                            else:
                                df[col] = pd.to_numeric(numeric, downcast='integer')
                        elif filled > 0.5:
                            df[col] = pd.to_numeric(numeric, downcast='float')
                    except Exception:
                        pass
        gc.collect()
        return df

    def _optimize_dataframes(self):
        print(f'{_term("GEAR")} Финальная оптимизация памяти...')
        for table_name, df in self.data_cache.items():
            if len(df) == 0:
                continue
            if len(df) > 100000:
                gc.collect()

    def get_memory_usage(self):
        total_memory = 0
        for df in self.data_cache.values():
            total_memory += df.memory_usage(deep=True).sum() / 1024 / 1024
        return total_memory

    def get_table(self, table_name):
        """Таблица из памяти. Если имени нет в кэше, ищет то же имя без учёта регистра."""
        requested_upper = str(table_name or '').strip().upper()
        df = None
        cache_key = None
        if table_name in self.data_cache:
            df = self.data_cache[table_name]
            cache_key = table_name
        else:
            physical = self.TABLE_NAME_ALIASES.get(table_name)
            if physical and physical in self.data_cache:
                df = self.data_cache[physical]
                cache_key = physical
        if df is None:
            for k in self.data_cache:
                if str(k).strip().upper() == requested_upper:
                    df = self.data_cache[k]
                    cache_key = k
                    break
        if df is None and self._is_ausp_equipment_name(requested_upper):
            for k in self.data_cache:
                if self._is_ausp_equipment_name(k):
                    df = self.data_cache[k]
                    cache_key = k
                    break
        if df is None and self._is_tj30t_name(requested_upper):
            for k in self.data_cache:
                if self._is_tj30t_name(k):
                    df = self.data_cache[k]
                    cache_key = k
                    break
        if df is None and requested_upper == 'ZBUT0000P3VVI9':
            for k in self.data_cache:
                if str(k).strip().upper().startswith('ZBUT0000P3VVI9'):
                    df = self.data_cache[k]
                    cache_key = k
                    break
        if df is None:
            want = requested_upper.replace('_', '').replace(' ', '')
            if want:
                for k in self.data_cache:
                    compact = str(k).strip().upper().replace('_', '').replace(' ', '')
                    if compact == want:
                        df = self.data_cache[k]
                        cache_key = k
                        break
        if df is not None and (not df.empty) and (requested_upper == 'ADRC'):
            df = self._apply_adrc_reserved_filter(df, 'ADRC')
            if cache_key is not None:
                self.data_cache[cache_key] = df
        if df is not None:
            return df
        return None

    def table_exists(self, table_name):
        if table_name in self.data_cache:
            return True
        physical = self.TABLE_NAME_ALIASES.get(table_name)
        if physical is not None and physical in self.data_cache:
            return True
        requested_upper = str(table_name or '').strip().upper()
        for k in self.data_cache:
            if str(k).strip().upper() == requested_upper:
                return True
        if self._is_ausp_equipment_name(requested_upper):
            for k in self.data_cache:
                if self._is_ausp_equipment_name(k):
                    return True
        if self._is_tj30t_name(requested_upper):
            for k in self.data_cache:
                if self._is_tj30t_name(k):
                    return True
        if requested_upper == 'ZBUT0000P3VVI9':
            for k in self.data_cache:
                if str(k).strip().upper().startswith('ZBUT0000P3VVI9'):
                    return True
        want = requested_upper.replace('_', '').replace(' ', '')
        if want:
            for k in self.data_cache:
                compact = str(k).strip().upper().replace('_', '').replace(' ', '')
                if compact == want:
                    return True
        return False

    async def _load_single_table_async(self, table_name):
        """Async wrapper: reuse sync loader (parquet + bulk SQLite), run in thread pool."""
        try:
            loop = asyncio.get_running_loop()
            df = await loop.run_in_executor(None, self._load_single_table, table_name)
            return (table_name, df)
        except Exception as e:
            print(f'   {_term("ERROR")} {table_name}: {e}')
            return (table_name, None)

    async def load_selected_tables_to_ram_async(self, table_names: list, add_reference_tables: bool=True):
        to_load = self._collect_tables_to_load(table_names, add_reference_tables)
        if not to_load:
            print(f'   {_term("WARNING")} Нет таблиц для загрузки')
            return
        print(f'   {_term("INFO")} Async загрузка: {len(to_load)} таблиц (thread pool + parquet/SQLite)')
        loaded_count = 0
        pending = [asyncio.create_task(self._load_single_table_async(t)) for t in to_load]
        for task in asyncio.as_completed(pending):
            try:
                res = await task
            except Exception as e:
                loaded_count += 1
                print(f'   {_term("ERROR")} загрузка: {e}')
                _notify_load_progress(self, loaded_count, len(to_load), '')
                continue
            tname, df = res
            loaded_count += 1
            if df is not None:
                self._store_loaded_table(tname, df)
                row_count = len(df)
                mem = df.memory_usage(deep=True).sum() / 1024 / 1024
                if row_count > 0:
                    print(f'   [{loaded_count}/{len(to_load)}] {_term("SUCCESS")} {tname}: {row_count:,} строк, {mem:.1f} MB')
                else:
                    print(f'   [{loaded_count}/{len(to_load)}] {_term("WARNING")} {tname}: таблица пустая')
            else:
                print(f'   [{loaded_count}/{len(to_load)}] {_term("ERROR")} {tname}: ошибка загрузки')
            _notify_load_progress(self, loaded_count, len(to_load), tname)
        print(f'   {_term("INFO")} Постобработка (DFKKBPTAXNUM, AUSP, алиасы таблиц, дедупликация партнёров)...')
        self._finalize_load_postprocess()
        _notify_load_progress(self, len(to_load), len(to_load), 'постобработка')
        total_rows = sum((len(d) for d in self.data_cache.values()))
        total_mem = self.get_memory_usage()
        print(f'{_term("CHECKMARK")} Async загрузка завершена: {total_rows:,} строк, {total_mem:.1f} MB')

    def load_selected_tables_to_ram_async_sync(self, table_names: list, add_reference_tables: bool=True):
        # Не зависит от aiosqlite: _load_single_table_async → run_in_executor
        try:
            asyncio.run(self.load_selected_tables_to_ram_async(table_names, add_reference_tables))
        except Exception as e:
            print(f'   {_term("WARNING")} Async load failed ({e}), sync fallback')
            self.load_selected_tables_to_ram(table_names, add_reference_tables)