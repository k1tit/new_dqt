import argparse
import os
import sys

import pandas as pd

_PROJECT_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if _PROJECT_ROOT not in sys.path:
    sys.path.insert(0, _PROJECT_ROOT)

from core.memory_manager import MemoryManager
from utils.column_map_resolver import apply_column_headers_for_rules
from utils.material_rule_evaluator import _matnr, _zfill_code, filter_frame_to_marc_matnrs, find_col, marc_matnr_key_set
from utils.sap_fixed_headers import apply_fixed_sap_header
from utils.sqlite_safe import connect_sqlite, resolve_database_path

MATNR_NAMES = ('MATNR', 'material_code', 'MATERIAL', 'MATERIAL_NUMBER')
MVGR2_NAMES = ('MVGR2', 'flavour_code', 'FLAVOR', 'FLAVOUR')
VKORG_NAMES = ('VKORG', 'sales_org_code', 'SALES_ORG', 'SOrg', 'SOrg_')
VTWEG_NAMES = ('VTWEG', 'distribution_channel_code', 'DChl', 'DCHL')
PRODH_NAMES = ('PRODH', 'PRDHA', 'product_hierarchy', 'product_hierarchy_code')
MVGR1_NAMES = ('MVGR1', 'brand_code')


def compact_name(value) -> str:
    return str(value or '').strip().upper().replace('_', '').replace(' ', '')


def table_names(conn):
    return [row[0] for row in conn.execute("SELECT name FROM sqlite_master WHERE type='table' ORDER BY 1")]


def find_table(names, want):
    exact = None
    compact = None
    want_u = str(want).strip().upper()
    want_c = compact_name(want)
    for name in names:
        upper = str(name).strip().upper()
        if upper == want_u:
            exact = name
            break
        if compact is None and compact_name(name) == want_c:
            compact = name
    return exact or compact


def apply_rule_map(df, table_name):
    work = apply_fixed_sap_header(df, table_name)
    return apply_column_headers_for_rules(work, table_name, project_root=_PROJECT_ROOT, log_renames=True)


def cell_text(value) -> str:
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return ''
    text = str(value).strip()
    if text.lower() in {'nan', 'none', '<na>'}:
        return ''
    return text


def pick_view(df: pd.DataFrame) -> pd.DataFrame:
    matnr_col = find_col(df, MATNR_NAMES)
    vkorg_col = find_col(df, VKORG_NAMES)
    vtweg_col = find_col(df, VTWEG_NAMES)
    mvgr2_col = find_col(df, MVGR2_NAMES)
    prodh_col = find_col(df, PRODH_NAMES)
    mvgr1_col = find_col(df, MVGR1_NAMES)
    if not matnr_col or not mvgr2_col:
        sample = ', '.join(str(col) for col in list(df.columns)[:20])
        raise SystemExit(f'В кадре нет MATNR или MVGR2. Есть: {sample}')
    out = pd.DataFrame({
        'MATNR': df[matnr_col].map(cell_text),
        'VKORG': df[vkorg_col].map(cell_text) if vkorg_col else '',
        'VTWEG': df[vtweg_col].map(cell_text) if vtweg_col else '',
        'MVGR2': df[mvgr2_col].map(cell_text),
        'PRODH': df[prodh_col].map(cell_text) if prodh_col else '',
        'MVGR1': df[mvgr1_col].map(cell_text) if mvgr1_col else '',
        '_DQ_MATNR': _matnr(df[matnr_col]),
        '_DQ_VKORG': _zfill_code(df[vkorg_col], 4) if vkorg_col else '',
        '_DQ_VTWEG': _zfill_code(df[vtweg_col], 2) if vtweg_col else '',
    })
    return out


def print_rows(title: str, view: pd.DataFrame, matnr_key: str) -> pd.DataFrame:
    rows = view.loc[view['_DQ_MATNR'].eq(matnr_key)].copy()
    print()
    print(title)
    print(f'строк всего в кадре: {len(view):,}')
    print(f'строк {matnr_key}: {len(rows):,}')
    if rows.empty:
        print('строк этого материала нет')
        return rows
    keys = rows.groupby(['_DQ_VKORG', '_DQ_VTWEG'], dropna=False).size()
    print(f'ключей VKORG+VTWEG: {len(keys):,}')
    print(f'ключей с повтором: {int(keys.gt(1).sum()):,}')
    show = rows[['MATNR', 'VKORG', 'VTWEG', 'MVGR2', 'MVGR1', 'PRODH']].copy()
    print(show.to_string(index=False))
    return rows


def parquet_status(manager: MemoryManager) -> None:
    path = manager._parquet_path_for_table('MVKE')
    fingerprint_path = manager._fingerprint_path(path)
    print(f'parquet MVKE: {path}')
    print(f'parquet файл есть: {"да" if os.path.isfile(path) else "нет"}')
    print(f'fingerprint есть: {"да" if os.path.isfile(fingerprint_path) else "нет"}')
    saved = manager._read_saved_fingerprint(path)
    current = manager._db_fingerprint()
    print(f'fingerprint parquet: {saved}')
    print(f'fingerprint базы: {current}')
    print(f'fingerprint совпал: {"да" if saved == current else "нет"}')


def read_sqlite_table(db_path: str, table_name: str) -> pd.DataFrame:
    with connect_sqlite(db_path, for_bulk_read=True) as conn:
        names = table_names(conn)
        found = find_table(names, table_name)
        if not found:
            raise SystemExit(f'В базе нет таблицы {table_name}')
        print(f'SQLite таблица {table_name}: {found}')
        return pd.read_sql_query(f'SELECT * FROM "{found}"', conn)


def main() -> None:
    parser = argparse.ArgumentParser(description='MVKE глазами чекера и напрямую из SQLite')
    parser.add_argument('--db', default=None)
    parser.add_argument('--matnr', default='15002060')
    args = parser.parse_args()

    db_path, source = resolve_database_path(_PROJECT_ROOT, args.db, must_exist=True)
    matnr_key = str(args.matnr).strip().lstrip('0') or '0'
    print(f'База: {db_path} ({source})')
    print(f'Материал: {args.matnr} -> {matnr_key}')

    manager = MemoryManager(db_path, use_parquet_cache=True, rebuild_parquet_cache=False, load_profile='material')
    parquet_status(manager)

    print()
    print('Загрузка MARC путём чекера')
    manager.ensure_table_loaded('MARC', reload_if_empty=True)
    marc_raw = manager.get_table('MARC')
    if marc_raw is None or marc_raw.empty:
        raise SystemExit('MARC не загрузился')
    marc = apply_rule_map(marc_raw, 'MARC')
    allowed = marc_matnr_key_set(marc)
    print(f'MARC.MATNR в allow-list: {len(allowed):,}')
    print(f'материал в MARC: {"да" if matnr_key in allowed else "нет"}')

    print()
    print('Загрузка MVKE путём чекера')
    manager.ensure_table_loaded('MVKE', reload_if_empty=True)
    mvke_raw = manager.get_table('MVKE')
    if mvke_raw is None or mvke_raw.empty:
        raise SystemExit('MVKE не загрузился')
    print(f'MVKE после MemoryManager: {len(mvke_raw):,} строк, столбцов {len(mvke_raw.columns)}')
    mvgr2_col = find_col(mvke_raw, MVGR2_NAMES)
    if mvgr2_col:
        print(f'MVGR2 dtype после MemoryManager: {mvke_raw[mvgr2_col].dtype}')
    mvke_mapped = apply_rule_map(mvke_raw, 'MVKE')
    mvke_scoped, _col, skip_reason = filter_frame_to_marc_matnrs(mvke_mapped, 'MVKE', allowed)
    if skip_reason:
        print(f'MARC-фильтр: {skip_reason}')
    checker_view = pick_view(mvke_scoped)
    checker_rows = print_rows('Чекер: MVKE после шапки и среза MARC', checker_view, matnr_key)

    sqlite_mvke = apply_rule_map(read_sqlite_table(db_path, 'MVKE'), 'MVKE')
    sqlite_view = pick_view(sqlite_mvke)
    sqlite_rows = print_rows('SQLite напрямую: MVKE после шапки', sqlite_view, matnr_key)

    print()
    print('Сверка')
    print(f'чекер строк материала: {len(checker_rows):,}')
    print(f'SQLite строк материала: {len(sqlite_rows):,}')
    checker_keys = set(zip(checker_rows['_DQ_VKORG'], checker_rows['_DQ_VTWEG'], checker_rows['MVGR2'])) if len(checker_rows) else set()
    sqlite_keys = set(zip(sqlite_rows['_DQ_VKORG'], sqlite_rows['_DQ_VTWEG'], sqlite_rows['MVGR2'])) if len(sqlite_rows) else set()
    only_checker = sorted(checker_keys - sqlite_keys)
    only_sqlite = sorted(sqlite_keys - checker_keys)
    print(f'есть только у чекера: {only_checker if only_checker else "нет"}')
    print(f'есть только в SQLite: {only_sqlite if only_sqlite else "нет"}')
    same = len(checker_rows) == len(sqlite_rows) and not only_checker and not only_sqlite
    print(f'кадры совпали: {"да" if same else "нет"}')


if __name__ == '__main__':
    main()
