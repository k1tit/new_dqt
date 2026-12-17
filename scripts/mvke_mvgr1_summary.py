"""Сводка MVKE: MATNR, английское описание, MVGR1.

Строки материала с заполненным MARA.MMSTA не входят, если колонка есть в MARA.
"""

import argparse
import os
import sys
from datetime import datetime

import pandas as pd

_PROJECT_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if _PROJECT_ROOT not in sys.path:
    sys.path.insert(0, _PROJECT_ROOT)

from utils.material_rule_evaluator import (
    _empty_mara_mmsta_keys,
    _english_makt,
    _filled,
    _matnr,
    find_col,
)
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


def build_summary(mvke: pd.DataFrame, makt: pd.DataFrame, mara: pd.DataFrame) -> tuple[pd.DataFrame, str]:
    matnr_col = find_col(mvke, ('MATNR', 'material_code', 'MATERIAL'))
    mvgr1_col = find_col(mvke, ('MVGR1',))
    if not matnr_col or not mvgr1_col:
        raise SystemExit('В MVKE нет MATNR или MVGR1')

    work = mvke[[matnr_col, mvgr1_col]].copy()
    work['MATNR'] = _matnr(work[matnr_col])
    work['MVGR1'] = work[mvgr1_col].where(_filled(work[mvgr1_col]), '')
    note = 'фильтр MARA.MMSTA не применён: колонки нет'
    allowed = _empty_mara_mmsta_keys(mara)
    if allowed is not None:
        before = len(work)
        work = work.loc[work['MATNR'].isin(allowed)].copy()
        note = f'оставлены материалы с пустым MARA.MMSTA: {before} -> {len(work)}'

    english, _ = _english_makt(makt)
    makt_matnr = find_col(english, ('MATNR', 'material_code', 'MATERIAL'))
    maktx_col = find_col(english, ('MAKTX', 'material_description'))
    lookup = {}
    if makt_matnr and maktx_col:
        keys = _matnr(english[makt_matnr])
        values = english[maktx_col]
        valid = keys.ne('0') & _filled(values)
        pairs = pd.DataFrame({'key': keys.loc[valid], 'value': values.loc[valid]})
        lookup = pairs.drop_duplicates('key', keep='first').set_index('key')['value'].to_dict()

    work['LOOKUP_MATERIAL_DESCRIPTION'] = work['MATNR'].map(lookup).fillna('')
    summary = (
        work[['MATNR', 'LOOKUP_MATERIAL_DESCRIPTION', 'MVGR1']]
        .drop_duplicates()
        .sort_values(['MATNR', 'MVGR1'], kind='mergesort')
        .reset_index(drop=True)
    )
    return summary, note


def main() -> None:
    parser = argparse.ArgumentParser(description='Сводка MVKE: MATNR, описание, MVGR1')
    parser.add_argument('--db', default=None)
    parser.add_argument('--out', default=None)
    args = parser.parse_args()
    db_path, source = resolve_database_path(_PROJECT_ROOT, args.db, must_exist=True)
    print(f'База: {db_path} ({source})')
    with connect_sqlite(db_path) as conn:
        mvke = _read_table(conn, 'MVKE')
        makt = _read_table(conn, 'MAKT')
        mara = _read_table(conn, 'MARA')
    summary, note = build_summary(mvke, makt, mara)
    print(note)
    print(f'Строк в сводке: {len(summary)}')
    os.makedirs(DEFAULT_OUTPUT_DIR, exist_ok=True)
    stamp = datetime.now().strftime('%Y%m%d_%H%M%S')
    out = args.out or os.path.join(DEFAULT_OUTPUT_DIR, f'mvke_mvgr1_summary_{stamp}.csv')
    summary.to_csv(out, index=False, encoding='utf-8-sig')
    print(f'Файл: {out}')


if __name__ == '__main__':
    main()
