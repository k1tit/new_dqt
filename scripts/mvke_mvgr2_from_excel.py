"""MVGR2 из сырых Excel MVKE по номеру материала.

Папка: C:\\Users\\rf137274\\Desktop\\new_dqt\\db\\MVKE
Колонки: MATNR, MVGR2. MARA не читается.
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

from mvke_mvgr2_by_group import DEFAULT_OUTPUT_DIR, build_mvgr2, _matnr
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


MATNR_NAMES = ('MATNR', 'MATERIAL', 'MATERIALNUMBER', 'material_code', 'MATERIAL_CODE')
MVGR2_NAMES = ('MVGR2', 'flavour_code', 'FLAVOR', 'FLAVOUR')


def _token(value) -> str:
    text = str(value or '').strip().upper()
    for char in (' ', '_', '.', '/', '\\', '-'):
        text = text.replace(char, '')
    return text


def _unique_columns(values) -> list[str]:
    seen: dict[str, int] = {}
    out = []
    for raw in values:
        base = str(raw).strip() or 'col'
        key = _token(base)
        n = seen.get(key, 0)
        seen[key] = n + 1
        out.append(base if n == 0 else f'{base}_{n}')
    return out


def _header_index(raw: pd.DataFrame) -> int | None:
    wanted = {_token(name) for name in MATNR_NAMES}
    limit = min(8, len(raw))
    for index in range(limit):
        tokens = {_token(value) for value in raw.iloc[index].tolist()}
        if tokens & wanted:
            return index
    return None


def _frame_from_raw(raw: pd.DataFrame, fallback_columns: list[str] | None):
    if raw is None or raw.empty:
        return pd.DataFrame(), fallback_columns
    index = _header_index(raw)
    if index is not None:
        columns = _unique_columns(raw.iloc[index].tolist())
        body = raw.iloc[index + 1:].copy()
        body.columns = columns
        body.reset_index(drop=True, inplace=True)
        return body, columns
    if fallback_columns:
        body = _assign_columns(raw.copy(), fallback_columns)
        return body, fallback_columns
    columns = _unique_columns(raw.iloc[0].tolist())
    body = raw.iloc[1:].copy()
    body.columns = columns
    body.reset_index(drop=True, inplace=True)
    print('  шапки MATNR нет, первая строка принята за заголовок')
    return body, columns


def _assign_columns(df: pd.DataFrame, columns: list[str]) -> pd.DataFrame:
    if len(df.columns) == len(columns):
        df.columns = columns
    elif len(df.columns) > len(columns):
        df.columns = columns + [f'extra_col_{i}' for i in range(len(columns), len(df.columns))]
    else:
        df.columns = columns[:len(df.columns)]
    return df


def _keep(df: pd.DataFrame) -> pd.DataFrame:
    matnr_col = find_col(df, MATNR_NAMES)
    mvgr2_col = find_col(df, MVGR2_NAMES)
    if not matnr_col or not mvgr2_col:
        sample = ', '.join(str(col) for col in list(df.columns)[:12])
        raise SystemExit(f'В файле нет номера материала или MVGR2. Есть: {sample}')
    out = df[[matnr_col, mvgr2_col]].copy()
    out.columns = ['MATNR', 'MVGR2']
    return out


def read_folder(folder: str) -> pd.DataFrame:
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
        raw = _read_data_file(path, header=None)
        frame, header = _frame_from_raw(raw, header)
        if frame.empty:
            print('  пустой, пропуск')
            continue
        part = _keep(frame)
        print(f'  строк: {len(part):,}')
        frames.append(part)
    if not frames:
        raise SystemExit(f'В {folder} нет строк')
    return pd.concat(frames, ignore_index=True)


def main() -> None:
    parser = argparse.ArgumentParser(description='MVGR2 из сырых Excel MVKE по номеру материала')
    parser.add_argument('--mvke', default=DEFAULT_MVKE_DIR)
    parser.add_argument('--matnr', default=None)
    parser.add_argument('--out', default=None)
    args = parser.parse_args()
    print(f'MVKE: {args.mvke}')
    mvke = read_folder(args.mvke)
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
    out = args.out or os.path.join(DEFAULT_OUTPUT_DIR, f'mvke_mvgr2_excel_{suffix}_{stamp}.csv')
    summary.to_csv(out, index=False, encoding='utf-8-sig')
    print(f'Файл: {out}')


if __name__ == '__main__':
    main()
