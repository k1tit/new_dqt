"""Проверка материалов cooler для RCCONF_278.1: выгрузка INOB/AUSP и матрица дверей."""

import json
import os
import sqlite3
import sys

_PROJECT_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if _PROJECT_ROOT not in sys.path:
    sys.path.insert(0, _PROJECT_ROOT)

from utils.sqlite_safe import resolve_database_path

MATERIALS = ('80002580', '80003540', '80004080')
MATRIX_REL = os.path.join('json files', 'conf_cde_category_door_equivalent.json')


def raw_text(value):
    if value is None:
        return ''
    text = str(value).strip()
    if text.lower() in {'none', 'null', 'nan', '<na>'}:
        return ''
    return text


def ltrim_zeros(value):
    text = raw_text(value)
    if text.endswith('.0'):
        head = text[:-2]
        if head.isdigit() or (head.startswith('-') and head[1:].isdigit()):
            text = head
    stripped = text.lstrip('0')
    return stripped or '0'


def table_names(conn):
    return [row[0] for row in conn.execute("SELECT name FROM sqlite_master WHERE type='table' ORDER BY 1")]


def table_columns(conn, table):
    return [row[1] for row in conn.execute(f'PRAGMA table_info("{table}")')]


def pick_column(columns, wanted):
    upper = {str(name).strip().upper(): name for name in columns}
    for item in wanted:
        if item in upper:
            return upper[item]
    return None


def find_table(names, candidates):
    upper = {str(name).strip().upper(): name for name in names}
    for item in candidates:
        if item in upper:
            return upper[item]
    return None


def load_matrix(path):
    with open(path, encoding='utf-8') as handle:
        payload = json.load(handle)
    rows = payload.get('mappings', payload if isinstance(payload, list) else [])
    allowed = {}
    for row in rows:
        if not isinstance(row, dict):
            continue
        category = str(row.get('cde_category_code') or '').strip().upper()
        try:
            doors = round(float(row.get('door_equivalent')), 1)
        except (TypeError, ValueError):
            continue
        if category:
            allowed.setdefault(category, set()).add(doors)
    return allowed


def parse_doors(atflv, atwrt):
    raw = raw_text(atflv) or raw_text(atwrt)
    if not raw:
        return None
    try:
        return round(float(raw.replace(',', '.')), 1)
    except (TypeError, ValueError):
        return None


def count_vequi(conn, table, matnr):
    columns = table_columns(conn, table)
    mat_col = pick_column(columns, ('MATNR', 'MZATNR', 'MATERIAL'))
    if not mat_col:
        return None
    row = conn.execute(
        f'SELECT COUNT(*) FROM "{table}" WHERE LTRIM(CAST("{mat_col}" AS TEXT), \'0\') = ?',
        (ltrim_zeros(matnr),),
    ).fetchone()
    return int(row[0]) if row else 0


def inob_cuobjs(conn, table, matnr):
    columns = table_columns(conn, table)
    obj_col = pick_column(columns, ('OBJEK', 'OBJECT'))
    mat_col = pick_column(columns, ('MATNR',))
    cu_col = pick_column(columns, ('CUOBJ', 'CUOBJ_IN', 'INSTANCE'))
    if not cu_col or (not obj_col and not mat_col):
        return None, []
    key = ltrim_zeros(matnr)
    clauses = []
    params = []
    if mat_col:
        clauses.append(f'LTRIM(CAST("{mat_col}" AS TEXT), \'0\') = ?')
        params.append(key)
    if obj_col:
        clauses.append(f'LTRIM(CAST("{obj_col}" AS TEXT), \'0\') = ?')
        params.append(key)
    rows = conn.execute(
        f'SELECT "{cu_col}" FROM "{table}" WHERE ' + ' OR '.join(clauses),
        params,
    ).fetchall()
    return len(rows), sorted({ltrim_zeros(row[0]) for row in rows if ltrim_zeros(row[0]) != '0'})


def ausp_chars(conn, table, cuobj):
    columns = table_columns(conn, table)
    obj_col = pick_column(columns, ('OBJEK', 'CUOBJ', 'EQUNR'))
    atinn_col = pick_column(columns, ('ATINN',))
    atwrt_col = pick_column(columns, ('ATWRT',))
    atflv_col = pick_column(columns, ('ATLFV', 'ATFLV'))
    if not obj_col or not atinn_col:
        return None
    select_flv = f'"{atflv_col}"' if atflv_col else 'NULL'
    select_wrt = f'"{atwrt_col}"' if atwrt_col else 'NULL'
    rows = conn.execute(
        f'SELECT "{atinn_col}", {select_wrt}, {select_flv} FROM "{table}" '
        f'WHERE LTRIM(CAST("{obj_col}" AS TEXT), \'0\') = ?',
        (ltrim_zeros(cuobj),),
    ).fetchall()
    category = None
    doors = None
    doors_raw = None
    for atinn, atwrt, atflv in rows:
        code = ltrim_zeros(atinn)
        if code == '30':
            category = raw_text(atwrt).upper() or None
        if code == '52':
            doors_raw = {'ATFLV': raw_text(atflv), 'ATWRT': raw_text(atwrt)}
            doors = parse_doors(atflv, atwrt)
    return {'rows': len(rows), 'category': category, 'doors': doors, 'doors_raw': doors_raw}


def main():
    db_path, db_source = resolve_database_path(_PROJECT_ROOT)
    matrix_path = os.path.join(_PROJECT_ROOT, MATRIX_REL)
    print(f'project: {_PROJECT_ROOT}')
    print(f'database: {db_path}')
    print(f'database source: {db_source}')
    print(f'matrix: {matrix_path}')
    if not os.path.isfile(db_path):
        raise SystemExit(f'база не найдена: {db_path}')
    if not os.path.isfile(matrix_path):
        raise SystemExit(f'матрица не найдена: {matrix_path}')

    allowed = load_matrix(matrix_path)
    conn = sqlite3.connect(db_path)
    try:
        names = table_names(conn)
        inob = find_table(names, ('INOB',))
        ausp = find_table(names, ('AUSP_EQUIPMENT', 'AUSP_EQUIPMEN'))
        vequi = find_table(names, ('V_EQUI',))
        print('INOB:', inob, table_columns(conn, inob) if inob else None)
        print('AUSP_EQUIPMENT:', ausp, table_columns(conn, ausp) if ausp else None)
        print('V_EQUI:', vequi, table_columns(conn, vequi) if vequi else None)
        if not inob or not ausp:
            raise SystemExit('нет INOB или AUSP_EQUIPMENT')

        for matnr in MATERIALS:
            print('=' * 60)
            print('MATNR', matnr)
            if vequi:
                vequi_n = count_vequi(conn, vequi, matnr)
                print('V_EQUI rows:', vequi_n if vequi_n is not None else 'нет колонки MATNR')
            inob_n, cuobjs = inob_cuobjs(conn, inob, matnr)
            if inob_n is None:
                raise SystemExit('в INOB нет колонок OBJEK/CUOBJ')
            print('INOB rows:', inob_n)
            if not cuobjs:
                print('материала нет в INOB')
                continue
            print('CUOBJ count:', len(cuobjs))
            print('CUOBJ:', ', '.join(cuobjs[:30]))
            for cuobj in cuobjs:
                chars = ausp_chars(conn, ausp, cuobj)
                if chars is None:
                    raise SystemExit('в AUSP_EQUIPMENT нет колонок OBJEK/ATINN')
                category = chars['category']
                doors = chars['doors']
                print(f'CUOBJ {cuobj}: AUSP rows={chars["rows"]}, ATINN30={category}, ATINN52={doors}, raw={chars["doors_raw"]}')
                if not category or doors is None:
                    print('category or doors empty: RCCONF_278.1 эту строку не оценивает')
                    continue
                if doors == 0:
                    print('двери = 0: значение заполнено, RCCONF_278.1 оценивает строку')
                allowed_doors = sorted(allowed.get(category, set()))
                pair_ok = doors in allowed.get(category, set())
                print('matrix has this pair:', pair_ok)
                print('allowed for category:', allowed_doors)
                if pair_ok:
                    print('итог: выгрузка и референс совпадают, правило должно дать успех')
                elif not allowed_doors:
                    print('итог: категории нет в референсе')
                else:
                    print('итог: материал есть в выгрузке, этой пары категория+двери нет в референсе')
    finally:
        conn.close()


if __name__ == '__main__':
    main()
