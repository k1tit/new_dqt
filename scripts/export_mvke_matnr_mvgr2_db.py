import argparse
import os
import sys
from datetime import datetime

import pandas as pd

_PROJECT_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if _PROJECT_ROOT not in sys.path:
    sys.path.insert(0, _PROJECT_ROOT)

from utils.column_map_resolver import apply_column_headers_for_rules
from utils.material_rule_evaluator import find_col
from utils.sap_fixed_headers import apply_fixed_sap_header
from utils.sqlite_safe import connect_sqlite, resolve_database_path

DEFAULT_OUTPUT_DIR = os.path.join(_PROJECT_ROOT, 'exports')
MATNR_NAMES = ('MATNR', 'material_code', 'MATERIAL', 'MATERIAL_NUMBER')
MVGR2_NAMES = ('MVGR2', 'flavour_code', 'FLAVOR', 'FLAVOUR')
VKORG_NAMES = ('VKORG', 'sales_org_code', 'SALES_ORG', 'SOrg', 'SOrg_')
VTWEG_NAMES = ('VTWEG', 'distribution_channel_code', 'DChl', 'DCHL')


def compact_name(value) -> str:
    return str(value or '').strip().upper().replace('_', '').replace(' ', '')


def table_names(conn):
    return [row[0] for row in conn.execute("SELECT name FROM sqlite_master WHERE type='table' ORDER BY 1")]


def find_mvke_table(names):
    exact = None
    compact = None
    for name in names:
        upper = str(name).strip().upper()
        if upper == 'MVKE':
            exact = name
            break
        if compact is None and compact_name(name) == 'MVKE':
            compact = name
    return exact or compact


def prepare_mvke(df: pd.DataFrame) -> pd.DataFrame:
    work = apply_fixed_sap_header(df, 'MVKE')
    work = apply_column_headers_for_rules(work, 'MVKE', project_root=_PROJECT_ROOT, log_renames=True)
    return work


def export_frame(df: pd.DataFrame) -> pd.DataFrame:
    matnr_col = find_col(df, MATNR_NAMES)
    mvgr2_col = find_col(df, MVGR2_NAMES)
    if not matnr_col or not mvgr2_col:
        sample = ', '.join(str(col) for col in list(df.columns)[:20])
        raise SystemExit(f'В MVKE нет MATNR или MVGR2. Есть: {sample}')
    out = pd.DataFrame({
        'MATNR': df[matnr_col].astype(str).str.strip(),
        'MVGR2': df[mvgr2_col].astype(str).str.strip(),
    })
    vkorg_col = find_col(df, VKORG_NAMES)
    vtweg_col = find_col(df, VTWEG_NAMES)
    if vkorg_col:
        out.insert(1, 'VKORG', df[vkorg_col].astype(str).str.strip())
    if vtweg_col:
        insert_at = 2 if vkorg_col else 1
        out.insert(insert_at, 'VTWEG', df[vtweg_col].astype(str).str.strip())
    return out


def main() -> None:
    parser = argparse.ArgumentParser(description='Выгрузка MVKE из базы: MATNR и MVGR2')
    parser.add_argument('--db', default=None)
    parser.add_argument('--out', default=None)
    args = parser.parse_args()

    db_path, source = resolve_database_path(_PROJECT_ROOT, args.db, must_exist=True)
    print(f'База: {db_path} ({source})')
    with connect_sqlite(db_path, for_bulk_read=True) as conn:
        names = table_names(conn)
        table = find_mvke_table(names)
        if not table:
            sample = ', '.join(names[:30])
            raise SystemExit(f'В базе нет таблицы MVKE. Первые таблицы: {sample}')
        print(f'Таблица: {table}')
        raw = pd.read_sql_query(f'SELECT * FROM "{table}"', conn)

    print(f'Сырых столбцов: {len(raw.columns)}')
    prepared = prepare_mvke(raw)
    out_df = export_frame(prepared)
    print(f'Строк: {len(out_df):,}')
    print(f'Материалов: {out_df["MATNR"].nunique():,}')
    os.makedirs(DEFAULT_OUTPUT_DIR, exist_ok=True)
    stamp = datetime.now().strftime('%Y%m%d_%H%M%S')
    out = args.out or os.path.join(DEFAULT_OUTPUT_DIR, f'mvke_matnr_mvgr2_db_{stamp}.csv')
    out_df.to_csv(out, index=False, encoding='utf-8-sig')
    print(f'Файл: {out}')


if __name__ == '__main__':
    main()
