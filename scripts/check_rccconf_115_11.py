"""Быстрая проверка списка KUNNR по RCCONF_115.11: почему строка не в ошибках."""

import argparse
import json
import os
import re
import sys
from collections import Counter

import pandas as pd

_PROJECT_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if _PROJECT_ROOT not in sys.path:
    sys.path.insert(0, _PROJECT_ROOT)

from utils.rule_exceptions import load_customer_partner_exceptions
from utils.sqlite_safe import connect_sqlite, resolve_database_path

DEFAULT_CUSTOMERS = os.path.join(os.path.dirname(__file__), 'kunnr_115_11.txt')
MATRIX_PATH = os.path.join(_PROJECT_ROOT, 'json files', 'conf_planning_group_matrix.json')
SKIP_KTOKD = frozenset({'9096', '9022', '9023', '9095'})
KUNNR_CANDIDATES = ('KUNNR', 'Customer', 'CUSTOMER', 'customer_code')
FDGRV_CANDIDATES = (
    'FDGRV', 'GrP', 'Plan. Group', 'Plan Group', 'Plan_Group', 'Planning group',
    'Planning_group', 'Planning Group', 'planning_group_code', 'Plng Group', 'Cash mgmt group',
)
ZTERM_CANDIDATES = ('ZTERM', 'PayT', 'Payment Terms', 'Payment_Terms', 'terms_of_payment_code')
BUKRS_CANDIDATES = ('BUKRS', 'CoCd', 'company_code', 'Company Code', 'Company_Code')
KTOKD_CANDIDATES = ('KTOKD', 'Group_1', 'Group 1', 'account_group_code', 'Account group', 'Account_group', 'CuGp')


def norm_id(value) -> str:
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return ''
    text = str(value).replace('\ufeff', '').replace('\xa0', ' ').strip().strip("'").strip('"')
    if text.lower() in {'', 'none', 'null', 'nan', '<na>', 'nat', '-', '.', 'n/a', 'na'}:
        return ''
    if re.fullmatch(r'\d+\.0+', text):
        text = text.split('.')[0]
    digits = re.sub(r'\D', '', text)
    if not digits:
        return ''
    return digits.zfill(10)


def norm_code(value) -> str:
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return ''
    text = str(value).replace('\xa0', ' ').replace('\ufeff', '').strip().strip("'").strip('"')
    if text.lower() in {'', 'none', 'null', 'nan', '<na>', 'nat', '-', '.', 'n/a', 'na'}:
        return ''
    if text.endswith('.0'):
        text = re.sub(r'\.0+$', '', text)
    return text


def load_ids(path: str) -> list[str]:
    seen = set()
    ordered = []
    with open(path, encoding='utf-8') as handle:
        for line in handle:
            token = line.strip().split(';')[0].split(',')[0].strip()
            if not token or token.upper() == 'KUNNR':
                continue
            key = norm_id(token)
            if key and key not in seen:
                seen.add(key)
                ordered.append(key)
    if not ordered:
        raise SystemExit(f'Список клиентов пуст: {path}')
    return ordered


def table_columns(conn, table: str) -> list[str]:
    rows = conn.execute(f'PRAGMA table_info("{table}")').fetchall()
    if not rows:
        raise SystemExit(f'Таблицы {table} нет в базе')
    return [row[1] for row in rows]


def compact_name(name: str) -> str:
    return re.sub(r'[^A-Z0-9]', '', str(name).strip().upper())


def pick_column(columns: list[str], candidates: tuple[str, ...], label: str) -> str:
    by_compact = {}
    for col in columns:
        by_compact.setdefault(compact_name(col), col)
    for name in candidates:
        found = by_compact.get(compact_name(name))
        if found:
            return found
    if label.endswith('FDGRV'):
        for col in columns:
            key = compact_name(col)
            if 'PLAN' in key and 'GR' in key:
                return col
    raise SystemExit(f'В таблице нет колонки {label}. Есть: {columns}')


def load_matrix(path: str) -> dict[str, set[str]]:
    with open(path, encoding='utf-8') as handle:
        payload = json.load(handle)
    rules = payload.get('rules') if isinstance(payload, dict) else None
    if not rules:
        raise SystemExit(f'Пустая матрица: {path}')
    out: dict[str, set[str]] = {}
    for item in rules:
        if not isinstance(item, dict):
            continue
        term = norm_code(item.get('terms_of_payment_code')).upper() or '*'
        plan = norm_code(item.get('planning_group_code')).upper()
        if plan:
            out.setdefault(term, set()).add(plan)
    if not out:
        raise SystemExit(f'В матрице нет пар ZTERM/FDGRV: {path}')
    return out


def fetch_rows(conn, table: str, key_col: str, ids: list[str], extra_cols: list[str]) -> pd.DataFrame:
    cols = [key_col] + [col for col in extra_cols if col and col != key_col]
    select = ', '.join(f'"{col}"' for col in cols)
    frames = []
    for start in range(0, len(ids), 400):
        batch = ids[start:start + 400]
        marks = ','.join(['?'] * len(batch))
        query = f'SELECT {select} FROM "{table}" WHERE TRIM(CAST("{key_col}" AS TEXT)) IN ({marks})'
        part = pd.read_sql_query(query, conn, params=batch)
        if not part.empty:
            frames.append(part)
    if not frames:
        return pd.DataFrame(columns=cols)
    return pd.concat(frames, ignore_index=True)


def classify(fdgrv: str, zterm: str, ktokd: str, matrix: dict[str, set[str]], partner_ok: bool) -> str:
    if fdgrv == '':
        return 'вне скоупа: пустой FDGRV, в ошибки не пишется'
    if ktokd.startswith('7'):
        return f'вне скоупа: KTOKD={ktokd} начинается с 7'
    if ktokd in SKIP_KTOKD:
        return f'вне скоупа: KTOKD={ktokd}'
    term = zterm.upper() if zterm else '*'
    allowed = set(matrix.get(term, set())) | set(matrix.get('*', set()))
    allowed_text = ', '.join(sorted(allowed)) if allowed else 'нет значения в матрице'
    if fdgrv.upper() in allowed:
        return f'в скоупе и успех: FDGRV={fdgrv} есть в матрице для ZTERM={term or "*"}'
    if partner_ok:
        return f'была бы ошибка (FDGRV={fdgrv}, допустимо {allowed_text}), снята исключением партнёра'
    return f'ошибка: FDGRV={fdgrv} нет в матрице для ZTERM={term or "*"} (допустимо: {allowed_text})'


def main():
    parser = argparse.ArgumentParser(description='Почему клиенты не попали в ошибки RCCONF_115.11')
    parser.add_argument('--db', default='', help='SQLite. По умолчанию config/database.json')
    parser.add_argument('--customers', default=DEFAULT_CUSTOMERS, help='Файл KUNNR, один на строку')
    parser.add_argument('--out', default='', help='CSV с разбором. По умолчанию exports/rccconf_115_11_why.csv')
    args = parser.parse_args()
    ids = load_ids(args.customers)
    db_path, source = resolve_database_path(_PROJECT_ROOT, args.db or None, must_exist=True)
    matrix = load_matrix(MATRIX_PATH)
    exceptions = load_customer_partner_exceptions()
    print(f'База: {db_path}')
    print(f'Источник: {source}')
    print(f'Клиентов в списке: {len(ids)}')
    conn = connect_sqlite(db_path, for_bulk_read=True)
    knb1_cols = table_columns(conn, 'KNB1')
    kna1_cols = table_columns(conn, 'KNA1')
    knb1_kunnr = pick_column(knb1_cols, KUNNR_CANDIDATES, 'KNB1.KUNNR')
    fdgrv_col = pick_column(knb1_cols, FDGRV_CANDIDATES, 'KNB1.FDGRV')
    zterm_col = pick_column(knb1_cols, ZTERM_CANDIDATES, 'KNB1.ZTERM')
    bukrs_col = next((col for col in knb1_cols if str(col).strip().upper() in {name.upper() for name in BUKRS_CANDIDATES}), '')
    kna1_kunnr = pick_column(kna1_cols, KUNNR_CANDIDATES, 'KNA1.KUNNR')
    ktokd_col = pick_column(kna1_cols, KTOKD_CANDIDATES, 'KNA1.KTOKD')
    knb1 = fetch_rows(conn, 'KNB1', knb1_kunnr, ids, [bukrs_col, fdgrv_col, zterm_col])
    kna1 = fetch_rows(conn, 'KNA1', kna1_kunnr, ids, [ktokd_col])
    conn.close()
    knb1['_key'] = knb1[knb1_kunnr].map(norm_id) if not knb1.empty else pd.Series(dtype=str)
    kna1['_key'] = kna1[kna1_kunnr].map(norm_id) if not kna1.empty else pd.Series(dtype=str)
    ktokd_by_key = {}
    if not kna1.empty:
        for key, value in zip(kna1['_key'], kna1[ktokd_col]):
            if key and key not in ktokd_by_key:
                ktokd_by_key[key] = norm_code(value)
    rows = []
    knb1_by_key = {}
    if not knb1.empty:
        for record in knb1.to_dict('records'):
            knb1_by_key.setdefault(record['_key'], []).append(record)
    for key in ids:
        partner_ok = key.lstrip('0') in exceptions or key in exceptions
        company_rows = knb1_by_key.get(key) or []
        ktokd = ktokd_by_key.get(key, '')
        if not company_rows:
            kna1_note = f'KNA1.KTOKD={ktokd}' if ktokd else 'нет строки KNA1'
            rows.append({
                'KUNNR': key,
                'BUKRS': '',
                'KTOKD': ktokd,
                'FDGRV': '',
                'ZTERM': '',
                'в_исключениях': 'да' if partner_ok else 'нет',
                'почему_не_ошибка': f'нет строки KNB1, в скоуп правила не входит; {kna1_note}',
            })
            continue
        for record in company_rows:
            fdgrv = norm_code(record.get(fdgrv_col))
            zterm = norm_code(record.get(zterm_col))
            bukrs = norm_code(record.get(bukrs_col)) if bukrs_col else ''
            rows.append({
                'KUNNR': key,
                'BUKRS': bukrs,
                'KTOKD': ktokd,
                'FDGRV': fdgrv,
                'ZTERM': zterm,
                'в_исключениях': 'да' if partner_ok else 'нет',
                'почему_не_ошибка': classify(fdgrv, zterm, ktokd, matrix, partner_ok),
            })
    out = pd.DataFrame(rows)
    out_path = args.out or os.path.join(_PROJECT_ROOT, 'exports', 'rccconf_115_11_why.csv')
    os.makedirs(os.path.dirname(out_path), exist_ok=True)
    out.to_csv(out_path, index=False, encoding='utf-8-sig', sep=';')
    print(f'Строк разбора: {len(out)}')
    print(f'CSV: {out_path}')
    counts = Counter(out['почему_не_ошибка'].map(lambda text: text.split(':')[0]))
    print('Сводка:')
    for label, count in counts.most_common():
        print(f'  {count:4d}  {label}')
    errors = out[out['почему_не_ошибка'].str.startswith('ошибка:')]
    print(f'Реальных ошибок по правилу: {len(errors)}')


if __name__ == '__main__':
    main()
