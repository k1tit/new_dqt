"""MVGR2 из MVKE по номеру материала.

Колонки: MATNR, MVGR2. Номер сравнивается без ведущих нулей.
Без --matnr выгружаются все материалы.
"""

import argparse
import os
import sys
from datetime import datetime

import pandas as pd

_PROJECT_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if _PROJECT_ROOT not in sys.path:
    sys.path.insert(0, _PROJECT_ROOT)

from utils.material_rule_evaluator import _filled, _matnr, find_col
from utils.sqlite_safe import connect_sqlite, resolve_database_path

DEFAULT_OUTPUT_DIR = os.path.join(_PROJECT_ROOT, 'exports')


def _read_table(conn, name: str) -> pd.DataFrame:
    row = conn.execute(
        "SELECT name FROM sqlite_master WHERE type='table' AND upper(name)=upper(?)",
        (name,),
    ).fetchone()
    if row is None:
        raise SystemExit(f'В базе нет таблицы {name}')
    return pd.read_sql_query(f'SELECT * FROM "{row[0]}"', conn)


def build_mvgr2(mvke: pd.DataFrame, matnr: str | None = None) -> tuple[pd.DataFrame, str]:
    matnr_col = find_col(mvke, ('MATNR', 'material_code', 'MATERIAL'))
    mvgr2_col = find_col(mvke, ('MVGR2', 'flavour_code'))
    if not matnr_col or not mvgr2_col:
        sample = ', '.join(str(col) for col in list(mvke.columns)[:12])
        raise SystemExit(f'В MVKE нет MATNR или MVGR2. Столбцов: {len(mvke.columns)}. Имена: {sample}')

    work = pd.DataFrame({
        'MATNR': _matnr(mvke[matnr_col]),
        'MVGR2': mvke[mvgr2_col].where(_filled(mvke[mvgr2_col]), ''),
    })
    work['MVGR2'] = work['MVGR2'].map(lambda value: str(value).strip())
    note = f'MVKE строк: {len(work):,}, материалов: {work["MATNR"].nunique():,}'
    if matnr:
        key = _matnr(pd.Series([matnr])).iloc[0]
        work = work.loc[work['MATNR'].eq(key)].copy()
        note += f'. Фильтр MATNR {key}: строк {len(work):,}'
    summary = (
        work[['MATNR', 'MVGR2']]
        .drop_duplicates()
        .sort_values(['MATNR', 'MVGR2'], kind='mergesort')
        .reset_index(drop=True)
    )
    return summary, note


def main() -> None:
    parser = argparse.ArgumentParser(description='MVGR2 из MVKE по номеру материала')
    parser.add_argument('--db', default=None)
    parser.add_argument('--matnr', default=None)
    parser.add_argument('--out', default=None)
    args = parser.parse_args()
    db_path, source = resolve_database_path(_PROJECT_ROOT, args.db, must_exist=True)
    print(f'База: {db_path} ({source})')
    with connect_sqlite(db_path) as conn:
        mvke = _read_table(conn, 'MVKE')
    summary, note = build_mvgr2(mvke, args.matnr)
    print(note)
    print(f'Уникальных пар MATNR + MVGR2: {len(summary)}')
    if args.matnr:
        if summary.empty:
            print('Строк нет')
        else:
            for value in summary['MVGR2'].tolist():
                print(repr(value) if value else "''")
    os.makedirs(DEFAULT_OUTPUT_DIR, exist_ok=True)
    stamp = datetime.now().strftime('%Y%m%d_%H%M%S')
    suffix = _matnr(pd.Series([args.matnr])).iloc[0] if args.matnr else 'all'
    out = args.out or os.path.join(DEFAULT_OUTPUT_DIR, f'mvke_mvgr2_by_matnr_{suffix}_{stamp}.csv')
    summary.to_csv(out, index=False, encoding='utf-8-sig')
    print(f'Файл: {out}')


if __name__ == '__main__':
    main()
