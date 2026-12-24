"""Сверка RCCONF_278.1 по базе и сырым выгрузкам INOB / AUSP_EQUIPMENT / V_EQUI."""

import argparse
import os
import sys
from glob import glob

import pandas as pd

_PROJECT_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if _PROJECT_ROOT not in sys.path:
    sys.path.insert(0, _PROJECT_ROOT)

from utils.equipment_matrix_rules import load_door_equivalent_matrix, to_decimal_doors
from utils.sqlite_safe import connect_sqlite, resolve_database_path

MATERIALS = ('80002580', '80003540', '80004080')
WANTED_ATINN = {'24', '27', '30', '52'}


def ltrim_zeros(value):
    text = str(value or '').strip()
    if text.endswith('.0') and text.replace('.', '', 1).replace('.0', '').isdigit():
        text = text[:-2]
    stripped = text.lstrip('0')
    return stripped or '0'


def compact_name(value) -> str:
    return str(value or '').strip().upper().replace('_', '').replace(' ', '')


def table_names(conn):
    return [row[0] for row in conn.execute("SELECT name FROM sqlite_master WHERE type='table' ORDER BY 1")]


def find_table(names, candidates):
    upper = {str(name).strip().upper(): name for name in names}
    compact = {compact_name(name): name for name in names}
    for item in candidates:
        if item in upper:
            return upper[item]
        hit = compact.get(compact_name(item))
        if hit:
            return hit
    return None


def table_columns(conn, table):
    return [row[1] for row in conn.execute(f'PRAGMA table_info("{table}")')]


def pick_column(columns, wanted):
    upper = {str(name).strip().upper(): name for name in columns}
    compact = {compact_name(name): name for name in columns}
    for item in wanted:
        if str(item).strip().upper() in upper:
            return upper[str(item).strip().upper()]
        hit = compact.get(compact_name(item))
        if hit:
            return hit
    return None


def sql_ltrim_eq(column):
    return f'LTRIM(CAST("{column}" AS TEXT), \'0\') = ?'


def fetch_rows(conn, table, where_sql, params):
    return pd.read_sql_query(f'SELECT * FROM "{table}" WHERE {where_sql}', conn, params=params)


def raw_text(value):
    if value is None:
        return ''
    text = str(value).strip()
    if text.lower() in {'none', 'null', 'nan', '<na>'}:
        return ''
    return text


def atinn_code(value):
    text = raw_text(value)
    if not text:
        return ''
    try:
        return str(int(float(text.replace(',', '.'))))
    except (TypeError, ValueError):
        return ltrim_zeros(text)


def list_dump_files(folder):
    if not folder or not os.path.isdir(folder):
        return []
    files = []
    for pattern in ('*.xlsx', '*.xls', '*.csv'):
        files.extend(glob(os.path.join(folder, pattern)))
        files.extend(glob(os.path.join(folder, '*', pattern)))
    return sorted(path for path in files if not os.path.basename(path).startswith('~$'))


def find_dump_folder(root, names):
    for name in names:
        for rel in (os.path.join('db', name), name):
            path = os.path.join(root, rel)
            if os.path.isdir(path):
                return path
    return None


def read_dump_file(path):
    ext = os.path.splitext(path)[1].lower()
    if ext == '.csv':
        frame = pd.read_csv(path, dtype=str, keep_default_na=False, encoding='utf-8-sig', sep=None, engine='python')
    else:
        frame = pd.read_excel(path, dtype=str)
    frame = frame.fillna('').astype(str)
    frame.columns = [str(col).strip() for col in frame.columns]
    return frame


def load_dump_folder(folder):
    files = list_dump_files(folder)
    frames = []
    for path in files:
        print(f'  файл {os.path.basename(path)}')
        frame = read_dump_file(path)
        print(f'    строк {len(frame):,}, столбцов {len(frame.columns)}')
        frames.append(frame)
    if not frames:
        return pd.DataFrame()
    return pd.concat(frames, ignore_index=True)


def filter_matnr(df, matnr, columns):
    if df is None or df.empty:
        return df
    key = ltrim_zeros(matnr)
    mask = pd.Series(False, index=df.index)
    for col in columns:
        if col and col in df.columns:
            mask = mask | df[col].map(ltrim_zeros).eq(key)
    return df.loc[mask].copy()


def print_inob_slice(label, frame, cols):
    print(f'{label}: {0 if frame is None else len(frame)}')
    if frame is None or frame.empty:
        return
    show = [col for col in cols if col and col in frame.columns]
    print(frame[show].head(20).to_string(index=False))
    if 'OBTAB' in frame.columns:
        print('  OBTAB', frame['OBTAB'].astype(str).str.strip().value_counts().to_dict())
    if 'KLART' in frame.columns:
        print('  KLART', frame['KLART'].astype(str).str.strip().value_counts().to_dict())


def ausp_for_cuobjs(ausp, obj_col, cuobjs):
    if ausp is None or ausp.empty or not obj_col or not cuobjs:
        return pd.DataFrame()
    keys = {ltrim_zeros(value) for value in cuobjs}
    return ausp.loc[ausp[obj_col].map(ltrim_zeros).isin(keys)].copy()


def summarize_ausp(label, frame, atinn_col, atwrt_col, atflv_col, matrix):
    print(label)
    if frame is None or frame.empty:
        print('  строк AUSP нет')
        return
    print(f'  строк AUSP: {len(frame):,}, объектов: {frame.iloc[:, 0].nunique() if len(frame.columns) else 0}')
    work = frame.copy()
    work['_ATINN'] = work[atinn_col].map(atinn_code) if atinn_col else ''
    print('  ATINN', work['_ATINN'].value_counts().to_dict())
    doors = work.loc[work['_ATINN'].eq('52')]
    cats = work.loc[work['_ATINN'].eq('30')]
    types = work.loc[work['_ATINN'].eq('24')]
    if atflv_col:
        print('  ATINN52 ATFLV raw', doors[atflv_col].map(raw_text).value_counts(dropna=False).head(15).to_dict() if not doors.empty else {})
    if atwrt_col:
        print('  ATINN52 ATWRT raw', doors[atwrt_col].map(raw_text).value_counts(dropna=False).head(15).to_dict() if not doors.empty else {})
        print('  ATINN30 ATWRT raw', cats[atwrt_col].map(raw_text).value_counts(dropna=False).head(15).to_dict() if not cats.empty else {})
        print('  ATINN24 ATWRT raw', types[atwrt_col].map(raw_text).value_counts(dropna=False).head(15).to_dict() if not types.empty else {})
    empty_doors = 0
    zero_doors = 0
    filled_doors = 0
    mismatch = 0
    passed = 0
    objek_col = None
    for col in frame.columns:
        if str(col).strip().upper() in {'OBJEK', 'CUOBJ'}:
            objek_col = col
            break
    if objek_col:
        cat_map = {}
        door_map = {}
        for _, row in cats.iterrows():
            cat_map[ltrim_zeros(row[objek_col])] = raw_text(row[atwrt_col]).upper() if atwrt_col else ''
        for _, row in doors.iterrows():
            flv = raw_text(row[atflv_col]) if atflv_col else ''
            wrt = raw_text(row[atwrt_col]) if atwrt_col else ''
            door_map[ltrim_zeros(row[objek_col])] = flv or wrt
        objects = sorted(set(cat_map) | set(door_map) | {ltrim_zeros(v) for v in frame[objek_col].tolist()})
        for key in objects:
            door_raw = door_map.get(key, '')
            door_val = to_decimal_doors(door_raw)
            cat = cat_map.get(key, '')
            if door_val is None:
                empty_doors += 1
                continue
            filled_doors += 1
            if door_val == 0:
                zero_doors += 1
            allowed = matrix.get(cat) or set()
            if door_val in allowed:
                passed += 1
            else:
                mismatch += 1
        print(f'  объектов с пустым ATINN52: {empty_doors}')
        print(f'  объектов с заполненным ATINN52: {filled_doors}, из них 0: {zero_doors}')
        print(f'  RCCONF_278.1 успех по паре категория+двери: {passed}')
        print(f'  RCCONF_278.1 ошибка по паре категория+двери: {mismatch}')
        print('  пустой ATINN52 правило RCCONF_278.1 не оценивает; 0 оценивает и даёт ошибку, если 0 нет в матрице')


def inspect_source(title, inob, ausp, vequi, matnr, matrix):
    print('=' * 70)
    print(title, 'MATNR', matnr)
    inob_matnr = pick_column(inob.columns, ('MATNR',)) if inob is not None and not inob.empty else None
    inob_objek = pick_column(inob.columns, ('OBJEK', 'OBJECT')) if inob is not None and not inob.empty else None
    inob_cuobj = pick_column(inob.columns, ('CUOBJ', 'CUOBJ_IN', 'INSTANCE')) if inob is not None and not inob.empty else None
    vequi_matnr = pick_column(vequi.columns, ('MATNR', 'MATERIAL')) if vequi is not None and not vequi.empty else None
    ausp_obj = pick_column(ausp.columns, ('OBJEK', 'CUOBJ', 'EQUNR')) if ausp is not None and not ausp.empty else None
    atinn_col = pick_column(ausp.columns, ('ATINN',)) if ausp is not None and not ausp.empty else None
    atwrt_col = pick_column(ausp.columns, ('ATWRT',)) if ausp is not None and not ausp.empty else None
    atflv_col = pick_column(ausp.columns, ('ATLFV', 'ATFLV')) if ausp is not None and not ausp.empty else None

    vequi_hit = filter_matnr(vequi, matnr, (vequi_matnr,)) if vequi is not None else pd.DataFrame()
    print('V_EQUI rows:', 0 if vequi_hit is None else len(vequi_hit))

    by_matnr = filter_matnr(inob, matnr, (inob_matnr,)) if inob is not None else pd.DataFrame()
    by_objek = filter_matnr(inob, matnr, (inob_objek,)) if inob is not None else pd.DataFrame()
    print_inob_slice('INOB by MATNR', by_matnr, (inob_cuobj, inob_objek, inob_matnr, 'OBTAB', 'KLART'))
    print_inob_slice('INOB by OBJEK', by_objek, (inob_cuobj, inob_objek, inob_matnr, 'OBTAB', 'KLART'))

    cuobjs = set()
    for frame in (by_matnr, by_objek):
        if frame is not None and not frame.empty and inob_cuobj:
            cuobjs.update(ltrim_zeros(v) for v in frame[inob_cuobj].tolist() if ltrim_zeros(v) != '0')
    print('CUOBJ count:', len(cuobjs))
    if cuobjs:
        sample = ', '.join(sorted(cuobjs)[:20])
        print('CUOBJ sample:', sample)

    ausp_hit = ausp_for_cuobjs(ausp, ausp_obj, cuobjs)
    summarize_ausp('AUSP_EQUIPMENT по найденным CUOBJ', ausp_hit, atinn_col, atwrt_col, atflv_col, matrix)
    if ausp_hit is not None and not ausp_hit.empty:
        show_cols = [col for col in (ausp_obj, atinn_col, atwrt_col, atflv_col, 'KLART') if col and col in ausp_hit.columns]
        print(ausp_hit[show_cols].head(30).to_string(index=False))


def load_db_table(conn, names, candidates):
    table = find_table(names, candidates)
    if not table:
        print('нет таблицы', candidates)
        return None, None
    print('таблица', table, 'столбцы', table_columns(conn, table)[:20])
    return table, pd.read_sql_query(f'SELECT * FROM "{table}"', conn)


def main():
    parser = argparse.ArgumentParser(description='Сверка 278 по базе и сырым выгрузкам')
    parser.add_argument('--db', default=None)
    parser.add_argument('--matnr', action='append', default=None)
    args = parser.parse_args()
    materials = tuple(args.matnr) if args.matnr else MATERIALS

    db_path, source = resolve_database_path(_PROJECT_ROOT, args.db, must_exist=True)
    matrix, matrix_path = load_door_equivalent_matrix()
    print(f'База: {db_path} ({source})')
    print(f'Матрица: {matrix_path}')
    print('Категории матрицы:', ', '.join(sorted(matrix)))

    with connect_sqlite(db_path, for_bulk_read=True) as conn:
        names = table_names(conn)
        _, inob = load_db_table(conn, names, ('INOB',))
        _, ausp = load_db_table(conn, names, ('AUSP_EQUIPMENT', 'AUSP_EQUIPMEN'))
        _, vequi = load_db_table(conn, names, ('V_EQUI',))
        if inob is None or ausp is None:
            raise SystemExit('в базе нет INOB или AUSP_EQUIPMENT')
        for matnr in materials:
            inspect_source('БАЗА', inob, ausp, vequi if vequi is not None else pd.DataFrame(), matnr, matrix)

    dump_inob = find_dump_folder(_PROJECT_ROOT, ('INOB',))
    dump_ausp = find_dump_folder(_PROJECT_ROOT, ('AUSP_EQUIPMENT', 'AUSP_EQUIPMEN'))
    dump_vequi = find_dump_folder(_PROJECT_ROOT, ('V_EQUI',))
    print('=' * 70)
    print('ВЫГРУЗКИ')
    print('INOB folder:', dump_inob)
    print('AUSP_EQUIPMENT folder:', dump_ausp)
    print('V_EQUI folder:', dump_vequi)
    if not dump_inob and not dump_ausp:
        print('папок выгрузки нет, сравнивать с файлами нечего')
        return
    print('читаю INOB')
    dump_inob_df = load_dump_folder(dump_inob) if dump_inob else pd.DataFrame()
    print('читаю AUSP_EQUIPMENT')
    dump_ausp_df = load_dump_folder(dump_ausp) if dump_ausp else pd.DataFrame()
    print('читаю V_EQUI')
    dump_vequi_df = load_dump_folder(dump_vequi) if dump_vequi else pd.DataFrame()
    for matnr in materials:
        inspect_source('ВЫГРУЗКА', dump_inob_df, dump_ausp_df, dump_vequi_df, matnr, matrix)


if __name__ == '__main__':
    main()
