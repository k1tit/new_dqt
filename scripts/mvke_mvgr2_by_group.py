"""Значения MVGR2 в MVKE для одной группы материалов.

LOOKUP_MATERIAL_GROUP берётся из MARA.MATKL.
По умолчанию группа 1001009.
"""

import argparse
import os
import sys
from datetime import datetime

import pandas as pd

_PROJECT_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if _PROJECT_ROOT not in sys.path:
    sys.path.insert(0, _PROJECT_ROOT)

from utils.material_rule_evaluator import _codes, _filled, _mara_code_lookup, _matnr, find_col
from utils.sap_fixed_headers import apply_fixed_sap_header
from utils.sqlite_safe import connect_sqlite, resolve_database_path

DEFAULT_OUTPUT_DIR = os.path.join(_PROJECT_ROOT, 'exports')
DEFAULT_GROUP = '1001009'


def _read_table(conn, name: str) -> pd.DataFrame:
    row = conn.execute(
        "SELECT name FROM sqlite_master WHERE type='table' AND upper(name)=upper(?)",
        (name,),
    ).fetchone()
    if row is None:
        raise SystemExit(f'В базе нет таблицы {name}')
    return pd.read_sql_query(f'SELECT * FROM "{row[0]}"', conn)


def build_mvgr2(mvke: pd.DataFrame, mara: pd.DataFrame, material_group: str) -> pd.DataFrame:
    matnr_col = find_col(mvke, ('MATNR', 'material_code', 'MATERIAL'))
    mvgr2_col = find_col(mvke, ('MVGR2', 'flavour_code'))
    if not matnr_col or not mvgr2_col:
        sample = ', '.join(str(col) for col in list(mvke.columns)[:12])
        raise SystemExit(f'В MVKE нет MATNR или MVGR2. Столбцов: {len(mvke.columns)}. Имена: {sample}')
    if not find_col(mara, ('MATNR', 'material_code', 'MATERIAL')) or not find_col(mara, ('MATKL', 'material_group_code')):
        mara = apply_fixed_sap_header(mara, 'MARA')
    if not find_col(mara, ('MATNR', 'material_code', 'MATERIAL')) or not find_col(mara, ('MATKL', 'material_group_code')):
        sample = ', '.join(str(col) for col in list(mara.columns)[:12])
        raise SystemExit(f'В MARA нет MATNR или MATKL. Столбцов: {len(mara.columns)}. Имена: {sample}')
    groups = _mara_code_lookup(mara, ('MATKL', 'material_group_code'))
    if not groups:
        raise SystemExit('MARA.MATKL найден, но значения группы пустые')

    wanted = _codes(pd.Series([material_group])).iloc[0]
    work = pd.DataFrame({
        'MATNR': _matnr(mvke[matnr_col]),
        'MVGR2': mvke[mvgr2_col].where(_filled(mvke[mvgr2_col]), ''),
    })
    work['LOOKUP_MATERIAL_GROUP'] = work['MATNR'].map(groups).fillna('')
    work = work.loc[work['LOOKUP_MATERIAL_GROUP'].eq(wanted)].copy()
    work['MVGR2'] = work['MVGR2'].map(lambda value: str(value).strip())
    summary = (
        work[['LOOKUP_MATERIAL_GROUP', 'MVGR2']]
        .drop_duplicates()
        .sort_values(['LOOKUP_MATERIAL_GROUP', 'MVGR2'], kind='mergesort')
        .reset_index(drop=True)
    )
    return summary


def main() -> None:
    parser = argparse.ArgumentParser(description='Уникальные MVGR2 для группы материалов')
    parser.add_argument('--db', default=None)
    parser.add_argument('--group', default=DEFAULT_GROUP)
    parser.add_argument('--out', default=None)
    args = parser.parse_args()
    db_path, source = resolve_database_path(_PROJECT_ROOT, args.db, must_exist=True)
    print(f'База: {db_path} ({source})')
    print(f'Группа: {args.group}')
    with connect_sqlite(db_path) as conn:
        mvke = _read_table(conn, 'MVKE')
        mara = _read_table(conn, 'MARA')
    summary = build_mvgr2(mvke, mara, args.group)
    print(f'Уникальных значений MVGR2: {len(summary)}')
    if summary.empty:
        print('Строк нет')
    else:
        for value in summary['MVGR2'].tolist():
            print(repr(value) if value else "''")
    os.makedirs(DEFAULT_OUTPUT_DIR, exist_ok=True)
    stamp = datetime.now().strftime('%Y%m%d_%H%M%S')
    out = args.out or os.path.join(DEFAULT_OUTPUT_DIR, f'mvke_mvgr2_{args.group}_{stamp}.csv')
    summary.to_csv(out, index=False, encoding='utf-8-sig')
    print(f'Файл: {out}')


if __name__ == '__main__':
    main()
