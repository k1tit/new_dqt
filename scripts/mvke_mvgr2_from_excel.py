"""Те же MVGR2 и LOOKUP_MATERIAL_GROUP, но из сырых Excel, не из SQLite.

MVKE: C:\\Users\\rf137274\\Desktop\\new_dqt\\db\\MVKE
Группа материалов: MARA.MATKL из соседней папки db\\MARA.
Чтение как при заливке: у первого файла шапка, у следующих первая строка — повтор шапки.
"""

import argparse
import os
import sys
from datetime import datetime
from glob import glob

import pandas as pd

_PROJECT_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if _PROJECT_ROOT not in sys.path:
    sys.path.insert(0, _PROJECT_ROOT)
_SCRIPTS = os.path.dirname(os.path.abspath(__file__))
if _SCRIPTS not in sys.path:
    sys.path.insert(0, _SCRIPTS)

from mvke_mvgr2_by_group import DEFAULT_GROUP, DEFAULT_OUTPUT_DIR, build_mvgr2
from utils.material_rule_evaluator import find_col

DEFAULT_MVKE_DIR = r'C:\Users\rf137274\Desktop\new_dqt\db\MVKE'


def _list_data_files(folder: str) -> list[str]:
    files = []
    for pattern in ('*.xlsx', '*.xls', '*.csv'):
        files.extend(glob(os.path.join(folder, pattern)))
    return sorted(path for path in files if not os.path.basename(path).startswith('~$'))


def _read_data_file(file_path: str, header=0) -> pd.DataFrame:
    hdr = 0 if header == 0 else None
    ext = os.path.splitext(file_path)[1].lower()
    if ext == '.csv':
        frame = pd.read_csv(
            file_path,
            dtype=str,
            header=hdr,
            keep_default_na=False,
            encoding='utf-8-sig',
            sep=None,
            engine='python',
        )
    else:
        frame = pd.read_excel(file_path, dtype=str, header=hdr)
    return frame.fillna('').astype(str)


def _assign_columns(df: pd.DataFrame, columns: list[str]) -> pd.DataFrame:
    if len(df.columns) == len(columns):
        df.columns = columns
    elif len(df.columns) > len(columns):
        df.columns = columns + [f'extra_col_{i}' for i in range(len(columns), len(df.columns))]
    else:
        df.columns = columns[:len(df.columns)]
    return df


def _keep(df: pd.DataFrame, names: tuple[str, ...]) -> pd.DataFrame:
    found = []
    for name in names:
        column = find_col(df, (name,))
        if column and column not in found:
            found.append(column)
    if len(found) != len(names):
        raise SystemExit(f'В файле нет колонок {names}. Есть: {list(df.columns)[:12]}')
    return df[found].copy()


def read_folder(folder: str, names: tuple[str, ...]) -> pd.DataFrame:
    if not os.path.isdir(folder):
        raise SystemExit(f'Нет папки {folder}')
    files = _list_data_files(folder)
    if not files:
        raise SystemExit(f'В {folder} нет .xlsx / .xls / .csv')
    frames = []
    header = None
    for index, path in enumerate(files, 1):
        size_mb = os.path.getsize(path) / (1024 * 1024)
        print(f'Файл {index}/{len(files)}: {os.path.basename(path)} ({size_mb:.1f} MB)')
        if index == 1:
            frame = _read_data_file(path, header=0)
            header = list(frame.columns)
        else:
            frame = _read_data_file(path, header=None)
            if len(frame) > 0:
                frame = frame.iloc[1:].reset_index(drop=True)
            frame = _assign_columns(frame, header)
        if frame.empty:
            print('  пустой, пропуск')
            continue
        part = _keep(frame, names)
        print(f'  строк: {len(part):,}')
        frames.append(part)
    if not frames:
        raise SystemExit(f'В {folder} нет строк')
    return pd.concat(frames, ignore_index=True)


def main() -> None:
    parser = argparse.ArgumentParser(description='MVGR2 из сырых Excel MVKE для группы материалов')
    parser.add_argument('--mvke', default=DEFAULT_MVKE_DIR)
    parser.add_argument('--mara', default=None)
    parser.add_argument('--group', default=DEFAULT_GROUP)
    parser.add_argument('--out', default=None)
    args = parser.parse_args()
    mara_dir = args.mara or os.path.join(os.path.dirname(os.path.abspath(args.mvke)), 'MARA')
    print(f'MVKE: {args.mvke}')
    print(f'MARA: {mara_dir}')
    print(f'Группа: {args.group}')
    mvke = read_folder(args.mvke, ('MATNR', 'MVGR2'))
    mara = read_folder(mara_dir, ('MATNR', 'MATKL'))
    summary, note = build_mvgr2(mvke, mara, args.group)
    print(note)
    print(f'Уникальных значений MVGR2: {len(summary)}')
    if summary.empty:
        print('Строк нет')
    else:
        for value in summary['MVGR2'].tolist():
            print(repr(value) if value else "''")
    os.makedirs(DEFAULT_OUTPUT_DIR, exist_ok=True)
    stamp = datetime.now().strftime('%Y%m%d_%H%M%S')
    out = args.out or os.path.join(DEFAULT_OUTPUT_DIR, f'mvke_mvgr2_excel_{args.group}_{stamp}.csv')
    summary.to_csv(out, index=False, encoding='utf-8-sig')
    print(f'Файл: {out}')


if __name__ == '__main__':
    main()
