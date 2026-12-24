"""Считает, сколько строк MVKE приходится на один MATNR+VKORG+VTWEG."""

import argparse
import os
import sys
from datetime import datetime

import pandas as pd

_PROJECT_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if _PROJECT_ROOT not in sys.path:
    sys.path.insert(0, _PROJECT_ROOT)

from utils.column_map_resolver import apply_column_headers_for_rules
from utils.material_rule_evaluator import _matnr, _zfill_code, find_col
from utils.sap_fixed_headers import apply_fixed_sap_header
from utils.sqlite_safe import connect_sqlite, resolve_database_path

DEFAULT_OUTPUT_DIR = os.path.join(_PROJECT_ROOT, 'exports')
KEY_COLS = ('_DQ_MATNR', '_DQ_VKORG', '_DQ_VTWEG')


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


def pick_columns(df: pd.DataFrame):
    matnr_col = find_col(df, ('MATNR', 'material_code', 'MATERIAL'))
    vkorg_col = find_col(df, ('VKORG', 'sales_org_code', 'SALES_ORG', 'SOrg', 'SOrg_'))
    vtweg_col = find_col(df, ('VTWEG', 'distribution_channel_code', 'DChl', 'DCHL'))
    mvgr2_col = find_col(df, ('MVGR2', 'flavour_code', 'FLAVOR', 'FLAVOUR'))
    prodh_col = find_col(df, ('PRODH', 'PRDHA', 'product_hierarchy', 'product_hierarchy_code'))
    mvgr1_col = find_col(df, ('MVGR1', 'brand_code'))
    return matnr_col, vkorg_col, vtweg_col, mvgr2_col, prodh_col, mvgr1_col


def key_frame(df: pd.DataFrame, matnr_col, vkorg_col, vtweg_col, mvgr2_col, prodh_col, mvgr1_col) -> pd.DataFrame:
    out = pd.DataFrame({
        'MATNR': df[matnr_col].astype(str),
        'VKORG': df[vkorg_col].astype(str),
        'VTWEG': df[vtweg_col].astype(str),
        '_DQ_MATNR': _matnr(df[matnr_col]),
        '_DQ_VKORG': _zfill_code(df[vkorg_col], 4),
        '_DQ_VTWEG': _zfill_code(df[vtweg_col], 2),
    })
    out['MVGR2'] = df[mvgr2_col].astype(str).str.strip() if mvgr2_col else ''
    out['PRODH'] = df[prodh_col].astype(str).str.strip() if prodh_col else ''
    out['MVGR1'] = df[mvgr1_col].astype(str).str.strip() if mvgr1_col else ''
    return out


def summarize(work: pd.DataFrame) -> dict:
    grouped = work.groupby(list(KEY_COLS), dropna=False)
    sizes = grouped.size()
    dup_keys = sizes[sizes.gt(1)]
    stats = {
        'rows': int(len(work)),
        'materials': int(work['_DQ_MATNR'].nunique()),
        'keys': int(len(sizes)),
        'keys_one': int(sizes.eq(1).sum()),
        'keys_dup': int(len(dup_keys)),
        'rows_on_dup_keys': int(dup_keys.sum()) if len(dup_keys) else 0,
        'max_rows_per_key': int(sizes.max()) if len(sizes) else 0,
        'exact_dup_rows': int(work.duplicated().sum()),
    }
    if dup_keys.empty:
        stats['dup_mvgr2_diff'] = 0
        stats['dup_mvgr2_same'] = 0
        stats['dup_prodh_diff'] = 0
        stats['dup_mvgr1_diff'] = 0
        return stats, sizes, pd.DataFrame()
    dup = work.merge(dup_keys.rename('KEY_ROWS'), left_on=list(KEY_COLS), right_index=True, how='inner')
    nunique = dup.groupby(list(KEY_COLS), dropna=False).agg(
        KEY_ROWS=('MATNR', 'size'),
        MVGR2_NUNIQUE=('MVGR2', 'nunique'),
        PRODH_NUNIQUE=('PRODH', 'nunique'),
        MVGR1_NUNIQUE=('MVGR1', 'nunique'),
        MVGR2_VALUES=('MVGR2', lambda s: ' | '.join(sorted({str(v) for v in s if str(v).strip()}))),
        PRODH_VALUES=('PRODH', lambda s: ' | '.join(sorted({str(v) for v in s if str(v).strip()}))),
        MVGR1_VALUES=('MVGR1', lambda s: ' | '.join(sorted({str(v) for v in s if str(v).strip()}))),
        MATNR=('MATNR', 'first'),
        VKORG=('VKORG', 'first'),
        VTWEG=('VTWEG', 'first'),
    ).reset_index()
    stats['dup_mvgr2_diff'] = int(nunique['MVGR2_NUNIQUE'].gt(1).sum())
    stats['dup_mvgr2_same'] = int(nunique['MVGR2_NUNIQUE'].eq(1).sum())
    stats['dup_prodh_diff'] = int(nunique['PRODH_NUNIQUE'].gt(1).sum())
    stats['dup_mvgr1_diff'] = int(nunique['MVGR1_NUNIQUE'].gt(1).sum())
    nunique = nunique.sort_values(['KEY_ROWS', '_DQ_MATNR', '_DQ_VKORG', '_DQ_VTWEG'], ascending=[False, True, True, True])
    return stats, sizes, nunique


def print_stats(stats: dict, sizes: pd.Series) -> None:
    print(f'MVKE строк: {stats["rows"]:,}')
    print(f'материалов: {stats["materials"]:,}')
    print(f'уникальных ключей MATNR+VKORG+VTWEG: {stats["keys"]:,}')
    print(f'ключей с одной строкой: {stats["keys_one"]:,}')
    print(f'ключей с дублями: {stats["keys_dup"]:,}')
    print(f'строк на дублирующих ключах: {stats["rows_on_dup_keys"]:,}')
    print(f'максимум строк на один ключ: {stats["max_rows_per_key"]:,}')
    print(f'полных повторных строк: {stats["exact_dup_rows"]:,}')
    if stats['keys_dup']:
        print(f'дублирующих ключей с разным MVGR2: {stats["dup_mvgr2_diff"]:,}')
        print(f'дублирующих ключей с одним MVGR2: {stats["dup_mvgr2_same"]:,}')
        print(f'дублирующих ключей с разным PRODH: {stats["dup_prodh_diff"]:,}')
        print(f'дублирующих ключей с разным MVGR1: {stats["dup_mvgr1_diff"]:,}')
        print('распределение числа строк на ключ:')
        print(sizes.value_counts().sort_index().to_string())
        print('итог: в MVKE есть дубли ключа MATNR+VKORG+VTWEG, сначала чистить загрузку, потом пересчитывать RPCONF_65.2')
    else:
        print('итог: ключ MATNR+VKORG+VTWEG в MVKE уникален, дубли загрузки эту проверку не объясняют')


def main() -> None:
    parser = argparse.ArgumentParser(description='Дубли MVKE по ключу MATNR+VKORG+VTWEG')
    parser.add_argument('--db', default=None)
    parser.add_argument('--matnr', default=None)
    parser.add_argument('--out', default=None)
    parser.add_argument('--top', type=int, default=20)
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
    print('Сырые имена:', ', '.join(str(col) for col in list(raw.columns)[:20]))
    prepared = prepare_mvke(raw)
    matnr_col, vkorg_col, vtweg_col, mvgr2_col, prodh_col, mvgr1_col = pick_columns(prepared)
    missing = [name for name, col in (('MATNR', matnr_col), ('VKORG', vkorg_col), ('VTWEG', vtweg_col)) if not col]
    if missing:
        sample = ', '.join(str(col) for col in list(prepared.columns)[:20])
        raise SystemExit(f'В MVKE нет колонок {", ".join(missing)}. Есть: {sample}')
    print(f'Колонки: MATNR={matnr_col}, VKORG={vkorg_col}, VTWEG={vtweg_col}, MVGR2={mvgr2_col}, PRODH={prodh_col}, MVGR1={mvgr1_col}')

    work = key_frame(prepared, matnr_col, vkorg_col, vtweg_col, mvgr2_col, prodh_col, mvgr1_col)
    if args.matnr:
        key = _matnr(pd.Series([args.matnr])).iloc[0]
        work = work.loc[work['_DQ_MATNR'].eq(key)].copy()
        print(f'Фильтр MATNR {key}: строк {len(work):,}')
        if work.empty:
            raise SystemExit('После фильтра MATNR строк нет')

    stats, sizes, dup = summarize(work)
    print_stats(stats, sizes)
    if not dup.empty:
        top_n = max(1, int(args.top))
        print(f'Первые {min(top_n, len(dup))} дублирующих ключей:')
        show = dup.head(top_n)[['_DQ_MATNR', '_DQ_VKORG', '_DQ_VTWEG', 'KEY_ROWS', 'MVGR2_NUNIQUE', 'MVGR2_VALUES', 'PRODH_VALUES', 'MVGR1_VALUES']]
        print(show.to_string(index=False))
        os.makedirs(DEFAULT_OUTPUT_DIR, exist_ok=True)
        stamp = datetime.now().strftime('%Y%m%d_%H%M%S')
        suffix = _matnr(pd.Series([args.matnr])).iloc[0] if args.matnr else 'all'
        out = args.out or os.path.join(DEFAULT_OUTPUT_DIR, f'mvke_key_duplicates_{suffix}_{stamp}.csv')
        dup.to_csv(out, index=False, encoding='utf-8-sig')
        print(f'Файл дублей: {out}')


if __name__ == '__main__':
    main()
