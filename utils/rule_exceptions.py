"""Исключения по правилам: строка остаётся в оценке, но считается успешной."""
from __future__ import annotations

import json
import os
from functools import lru_cache
from typing import Optional

import pandas as pd

_PROJECT_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
_DEFAULT_PATH = os.path.join(_PROJECT_ROOT, 'json files', 'conf_rule_exceptions.json')
_CUSTOMER_PARTNERS_PATH = os.path.join(
    _PROJECT_ROOT, 'json files', 'customer_partner_exceptions.json'
)


def _norm_value(raw) -> str:
    if raw is None or (isinstance(raw, float) and pd.isna(raw)):
        return ''
    text = str(raw).replace('\ufeff', '').replace('\xa0', ' ').strip()
    text = text.rstrip(';:').strip()
    text = ' '.join(text.split())
    return text.casefold()


def _norm_partner(raw) -> str:
    if raw is None or (isinstance(raw, float) and pd.isna(raw)):
        return ''
    text = str(raw).strip()
    if not text or text.lower() in ('none', 'null', 'nan', 'na'):
        return ''
    if text.endswith('.0') and text[:-2].isdigit():
        text = text[:-2]
    if text.isdigit() or (text.startswith('-') and text[1:].isdigit()):
        text = text.lstrip('0') or '0'
    return text


@lru_cache(maxsize=4)
def load_rule_exceptions(path: Optional[str] = None) -> dict:
    file_path = path or _DEFAULT_PATH
    if not os.path.isfile(file_path):
        return {}
    with open(file_path, encoding='utf-8') as fh:
        data = json.load(fh)
    out = {}
    for rule_code, payload in (data or {}).items():
        if str(rule_code).startswith('_') or not isinstance(payload, dict):
            continue
        code = str(rule_code).strip().upper()
        values = {
            _norm_value(v)
            for v in (payload.get('values') or payload.get('cities') or [])
            if _norm_value(v)
        }
        partners = {
            _norm_partner(v)
            for v in (payload.get('partners') or payload.get('kunnr') or [])
            if _norm_partner(v)
        }
        out[code] = {'values': frozenset(values), 'partners': frozenset(partners)}
    return out


def _is_customer_rule(rule_code: str) -> bool:
    return str(rule_code or '').strip().upper().startswith('RC')


@lru_cache(maxsize=2)
def load_customer_partner_exceptions(path: Optional[str] = None) -> frozenset:
    file_path = path or _CUSTOMER_PARTNERS_PATH
    if not os.path.isfile(file_path):
        return frozenset()
    with open(file_path, encoding='utf-8') as fh:
        data = json.load(fh)
    raw = data if isinstance(data, list) else (data or {}).get('partners') or (data or {}).get('kunnr') or []
    return frozenset(_norm_partner(v) for v in raw if _norm_partner(v))


def _partners_for_rule(rule_code: str, path: Optional[str] = None) -> frozenset:
    code = str(rule_code or '').strip().upper()
    cfg = load_rule_exceptions(path).get(code) or {}
    partners = set(cfg.get('partners') or ())
    if _is_customer_rule(code):
        partners |= set(load_customer_partner_exceptions())
    return frozenset(p for p in partners if p)


def find_partner_column(columns) -> Optional[str]:
    wanted = {
        'KUNNR', 'PARTNER', 'CUSTOMER', 'CUSTOMER_CODE', 'BPARTNER',
        'BUSINESS_PARTNER', 'KUNDE',
    }
    by_upper = {str(c).strip().upper(): c for c in columns}
    for key in ('KUNNR', 'PARTNER', 'CUSTOMER', 'CUSTOMER_CODE', 'BPARTNER', 'BUSINESS_PARTNER', 'KUNDE'):
        if key in by_upper:
            return by_upper[key]
    for upper, col in by_upper.items():
        compact = upper.replace(' ', '').replace('_', '')
        if compact in wanted or 'KUNNR' in upper or upper.endswith('PARTNER'):
            return col
    return None


def value_exception_mask(series: pd.Series, rule_code: str, path: Optional[str] = None) -> pd.Series:
    cfg = load_rule_exceptions(path).get(str(rule_code or '').strip().upper()) or {}
    allowed = cfg.get('values') or frozenset()
    if not allowed:
        return pd.Series(False, index=series.index)
    normalized = series.map(_norm_value)
    return normalized.isin(allowed)


def partner_exception_mask(df: pd.DataFrame, rule_code: str, path: Optional[str] = None) -> pd.Series:
    if df is None:
        return pd.Series(dtype=bool)
    allowed = _partners_for_rule(rule_code, path)
    if not allowed or df.empty:
        return pd.Series(False, index=df.index)
    partner_col = find_partner_column(df.columns)
    if not partner_col:
        return pd.Series(False, index=df.index)
    return df[partner_col].map(_norm_partner).isin(allowed)


def drop_forgiven_error_rows(rule_code: str, error_df: Optional[pd.DataFrame], path: Optional[str] = None):
    """Убирает из error_df партнёров-исключений. Возвращает (df, сколько снято)."""
    if error_df is None or not isinstance(error_df, pd.DataFrame) or error_df.empty:
        return error_df, 0
    if not _is_customer_rule(rule_code):
        return error_df, 0
    mask = partner_exception_mask(error_df, rule_code, path=path)
    if mask is None or not bool(mask.any()):
        return error_df, 0
    dropped = int(mask.sum())
    kept = error_df.loc[~mask].copy()
    print(f'      [EXCEPT] {rule_code}: {dropped:,} строк помечены как OK по исключениям партнёров')
    return kept, dropped


def clear_errors_for_exceptions(
    df: pd.DataFrame,
    rule_code: str,
    error_mask: pd.Series,
    *,
    value_col: Optional[str] = None,
    path: Optional[str] = None,
) -> pd.Series:
    """Снимает ошибку с исключений; total/оценка не меняются."""
    if error_mask is None or not bool(error_mask.any()):
        return error_mask
    out = error_mask.copy()
    forgiven = partner_exception_mask(df, rule_code, path=path)
    if value_col and value_col in df.columns:
        forgiven = forgiven | value_exception_mask(df[value_col], rule_code, path=path)
    if bool(forgiven.any()):
        n = int((out & forgiven).sum())
        if n:
            print(f'      [EXCEPT] {rule_code}: {n:,} строк помечены как OK по conf_rule_exceptions')
        out = out & ~forgiven
    return out
