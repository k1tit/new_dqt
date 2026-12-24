import argparse
import os
import sys
from datetime import datetime
from glob import glob

import pandas as pd

_PROJECT_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if _PROJECT_ROOT not in sys.path:
    sys.path.insert(0, _PROJECT_ROOT)

from utils.column_map_resolver import apply_column_headers_for_rules
from utils.material_rule_evaluator import find_col
from utils.sap_fixed_headers import apply_fixed_sap_header

DEFAULT_MVKE_DIR = r'C:\Users\rf137274\Desktop\new_dqt\db\MVKE'
DEFAULT_OUTPUT_DIR = os.path.join(_PROJECT_ROOT, 'exports')
MATNR_NAMES = ('MATNR', 'MATERIAL', 'MATERIALNUMBER', 'material_code', 'MATERIAL_CODE', 'MATERIAL_NUMBER')
MVGR2_NAMES = ('MVGR2', 'flavour_code', 'FLAVOR', 'FLAVOUR')
VKORG_NAMES = ('VKORG', 'sales_org_code', 'SALES_ORG', 'SOrg', 'SOrg_')
VTWEG_NAMES = ('VTWEG', 'distribution_channel_code', 'DChl', 'DCHL')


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


def _list_data_files(folder: str) -> list[str]:
    files = []
    for pattern in ('*.xlsx', '*.xls', '*.csv', '*.parquet'):
        files.extend(glob(os.path.join(folder, pattern)))
        files.extend(glob(os.path.join(folder, '*', pattern)))
    return sorted(path for path in files if not os.path.basename(path).startswith('~$'))


def _read_data_file(file_path: str) -> pd.DataFrame:
    ext = os.path.splitext(file_path)[1].lower()
    if ext == '.csv':
        frame = pd.read_csv(
            file_path,
            dtype=str,
            header=None,
            keep_default_na=False,
            encoding='utf-8-sig',
            sep=None,
            engine='python',
        )
    elif ext == '.parquet':
        frame = pd.read_parquet(file_path).astype(str)
        frame = frame.fillna('')
        header = pd.DataFrame([list(frame.columns)])
        body = frame.copy()
        body.columns = range(len(body.columns))
        header.columns = range(len(header.columns))
        return pd.concat([header, body], ignore_index=True)
    else:
        frame = pd.read_excel(file_path, dtype=str, header=None)
    return frame.fillna('').astype(str)


def _header_index(raw: pd.DataFrame) -> int | None:
    wanted = {_token(name) for name in MATNR_NAMES}
    limit = min(8, len(raw))
    for index in range(limit):
        tokens = {_token(value) for value in raw.iloc[index].tolist()}
        if tokens & wanted:
            return index
    return None


def _frame_from_raw(raw: pd.DataFrame, file_name: str) -> pd.DataFrame:
    if raw is None or raw.empty:
        return pd.DataFrame()
    index = _header_index(raw)
    if index is None:
        sample = ', '.join(str(value) for value in list(raw.iloc[0].tolist())[:8])
        raise SystemExit(f'{file_name}: нет строки-шапки с MATNR. Первая строка: {sample}')
    columns = _unique_columns(raw.iloc[index].tolist())
    body = raw.iloc[index + 1:].copy()
    body.columns = columns
    body.reset_index(drop=True, inplace=True)
    work = apply_fixed_sap_header(body, 'MVKE')
    work = apply_column_headers_for_rules(work, 'MVKE', project_root=_PROJECT_ROOT, log_renames=True)
    return work


def export_frame(df: pd.DataFrame) -> pd.DataFrame:
    matnr_col = find_col(df, MATNR_NAMES)
    mvgr2_col = find_col(df, MVGR2_NAMES)
    if not matnr_col or not mvgr2_col:
        sample = ', '.join(str(col) for col in list(df.columns)[:20])
        raise SystemExit(f'В файле нет номера материала или MVGR2. Есть: {sample}')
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


def resolve_mvke_dir(explicit: str | None) -> str:
    if explicit:
        return explicit
    local = os.path.join(_PROJECT_ROOT, 'db', 'MVKE')
    if os.path.isdir(DEFAULT_MVKE_DIR):
        return DEFAULT_MVKE_DIR
    if os.path.isdir(local):
        return local
    return DEFAULT_MVKE_DIR


def read_folder(folder: str) -> pd.DataFrame:
    if not os.path.isdir(folder):
        raise SystemExit(f'Нет папки {folder}')
    files = _list_data_files(folder)
    if not files:
        raise SystemExit(f'В {folder} нет .xlsx / .xls / .csv / .parquet')
    frames = []
    for index, path in enumerate(files, 1):
        size_mb = os.path.getsize(path) / (1024 * 1024)
        print(f'Файл {index}/{len(files)}: {os.path.basename(path)} ({size_mb:.1f} MB)')
        raw = _read_data_file(path)
        frame = _frame_from_raw(raw, os.path.basename(path))
        if frame.empty:
            print('  пустой, пропуск')
            continue
        part = export_frame(frame)
        print(f'  строк: {len(part):,}')
        frames.append(part)
    if not frames:
        raise SystemExit(f'В {folder} нет строк')
    return pd.concat(frames, ignore_index=True)


def main() -> None:
    parser = argparse.ArgumentParser(description='Выгрузка MVKE из сырых файлов: MATNR и MVGR2')
    parser.add_argument('--mvke', default=None)
    parser.add_argument('--out', default=None)
    args = parser.parse_args()
    folder = resolve_mvke_dir(args.mvke)
    print(f'MVKE: {folder}')
    out_df = read_folder(folder)
    print(f'Строк: {len(out_df):,}')
    print(f'Материалов: {out_df["MATNR"].nunique():,}')
    os.makedirs(DEFAULT_OUTPUT_DIR, exist_ok=True)
    stamp = datetime.now().strftime('%Y%m%d_%H%M%S')
    out = args.out or os.path.join(DEFAULT_OUTPUT_DIR, f'mvke_matnr_mvgr2_raw_{stamp}.csv')
    out_df.to_csv(out, index=False, encoding='utf-8-sig')
    print(f'Файл: {out}')


if __name__ == '__main__':
    main()
