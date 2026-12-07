"""Подключение к SQLite и выбор файла базы.
Порядок: --db, переменная DQ_DATABASE, config/database.json, иначе самый новый db_*.db."""

from __future__ import annotations
import glob
import json
import os
import sqlite3
import time
from typing import List, Optional, Tuple
# Активный файл базы задаёт config/database.json, это имя — только запасной вариант.
DEFAULT_DB_FILENAME = 'db_april.db'
DB_CONFIG_REL = os.path.join('config', 'database.json')
ENV_DB_VAR = 'DQ_DATABASE'
DB_AUTOPICK_GLOB = 'db_*.db'
SQLITE_FILE_MAGIC = b'SQLite format 3\x00'
SQLITE_CONNECT_TIMEOUT_SEC = 120.0
SQLITE_BUSY_TIMEOUT_MS = 120000

def find_project_root(start_file: str) -> str:
    return find_dq_project_root(start_file)

def find_dq_project_root(start_file: str | None=None) -> str:
    here = os.path.dirname(os.path.abspath(start_file or __file__))
    cur = here
    for _ in range(12):
        if os.path.isfile(os.path.join(cur, 'main.py')):
            return cur
        parent = os.path.dirname(cur)
        if parent == cur:
            break
        cur = parent
    parent = os.path.dirname(here)
    for folder_name in ('data_quality_checker', 'job_project_clean'):
        candidate = os.path.join(parent, folder_name)
        if os.path.isfile(os.path.join(candidate, 'main.py')):
            return candidate
    return here

def default_db_path(project_file: str) -> str:
    root = find_project_root(project_file)
    path, _ = resolve_database_path(root)
    return path

def _normalize_db_spec(project_root: str, spec: str) -> str:
    spec = (spec or '').strip()
    if not spec:
        raise ValueError('пустое имя/путь к базе данных')
    if os.path.isabs(spec):
        return os.path.normpath(spec)
    return os.path.normpath(os.path.join(project_root, spec))

def load_database_config(project_root: str) -> dict:
    path = os.path.join(project_root, DB_CONFIG_REL)
    if not os.path.isfile(path):
        return {}
    try:
        with open(path, encoding='utf-8') as f:
            data = json.load(f)
        return data if isinstance(data, dict) else {}
    except (json.JSONDecodeError, OSError):
        return {}

def _mtime(path: str) -> float:
    try:
        return os.path.getmtime(path)
    except OSError:
        return 0.0

def _is_sqlite_file(path: str) -> bool:
    try:
        with open(path, 'rb') as f:
            return f.read(len(SQLITE_FILE_MAGIC)) == SQLITE_FILE_MAGIC
    except OSError:
        return False

def discover_database_files(project_root: str) -> List[str]:
    """Non-empty SQLite files matching db_*.db in the project root and its parent, newest first."""
    parent = os.path.dirname(os.path.normpath(project_root))
    found: List[Tuple[str, int]] = []
    seen: set[str] = set()
    for rank, directory in enumerate((project_root, parent)):
        if not directory or not os.path.isdir(directory):
            continue
        for path in glob.glob(os.path.join(directory, DB_AUTOPICK_GLOB)):
            path = os.path.normpath(path)
            key = os.path.normcase(path)
            if key in seen or not os.path.isfile(path):
                continue
            seen.add(key)
            if _is_sqlite_file(path):
                found.append((path, rank))
    found.sort(key=lambda item: (_mtime(item[0]), -item[1], item[0]), reverse=True)
    return [path for path, _ in found]

def autopick_database_path(project_root: str) -> Optional[Tuple[str, str]]:
    candidates = discover_database_files(project_root)
    if not candidates:
        return None
    path = candidates[0]
    stamp = time.strftime('%Y-%m-%d %H:%M', time.localtime(_mtime(path)))
    source = f'авто-выбор {os.path.basename(path)} в {os.path.dirname(path)} (изменён {stamp})'
    others = [os.path.basename(p) for p in candidates[1:4]]
    if others:
        source += f"; другие кандидаты: {', '.join(others)}"
    return (path, source)

def resolve_database_path(project_root: str, cli_path: Optional[str]=None, *, must_exist: bool=False) -> Tuple[str, str]:
    if cli_path and str(cli_path).strip():
        path = _normalize_db_spec(project_root, str(cli_path))
        source = 'аргумент --db'
    elif os.environ.get(ENV_DB_VAR, '').strip():
        path = _normalize_db_spec(project_root, os.environ[ENV_DB_VAR])
        source = f'переменная окружения {ENV_DB_VAR}'
    else:
        cfg = load_database_config(project_root)
        db_spec = (cfg.get('database') or '').strip()
        if db_spec:
            path = _normalize_db_spec(project_root, db_spec)
            period = (cfg.get('period') or '').strip()
            source = DB_CONFIG_REL.replace('\\', '/')
            if period:
                source += f' (period={period})'
        else:
            path = _normalize_db_spec(project_root, DEFAULT_DB_FILENAME)
            source = f'запасной DEFAULT_DB_FILENAME ({DEFAULT_DB_FILENAME})'
        if not os.path.isfile(path):
            picked = autopick_database_path(project_root)
            if picked is not None:
                missing = os.path.basename(path)
                path, autopick_source = picked
                source = f'{autopick_source}; {missing} не найден ({source})'
    if must_exist and (not os.path.isfile(path)):
        raise FileNotFoundError(f'Файл базы данных не найден: {path}\nИсточник: {source}. Положите .db в корень проекта и обновите {DB_CONFIG_REL} (поле database) или задайте {ENV_DB_VAR} / --db.')
    return (path, source)

def connect_sqlite(db_path: str, *, timeout: Optional[float]=None, busy_timeout_ms: Optional[int]=None, for_bulk_read: bool=False, **kwargs) -> sqlite3.Connection:
    """Open SQLite. for_bulk_read=True → mmap/cache PRAGMAs for faster full-table loads."""
    t = SQLITE_CONNECT_TIMEOUT_SEC if timeout is None else timeout
    bt = SQLITE_BUSY_TIMEOUT_MS if busy_timeout_ms is None else busy_timeout_ms
    conn = sqlite3.connect(db_path, timeout=t, **kwargs)
    try:
        conn.execute(f'PRAGMA busy_timeout = {int(bt)}')
        if for_bulk_read:
            # Read-heavy: memory-map DB file, larger page cache, RAM temp
            conn.execute('PRAGMA query_only = ON')
            conn.execute('PRAGMA temp_store = MEMORY')
            try:
                conn.execute('PRAGMA mmap_size = 8589934592')  # 8 GiB hint
            except Exception:
                pass
            try:
                conn.execute('PRAGMA cache_size = -2097152')  # ~2 GiB page cache
            except Exception:
                pass
            try:
                conn.execute('PRAGMA synchronous = OFF')  # safe with query_only
            except Exception:
                pass
    except Exception:
        pass
    return conn

def probe_db_writable(db_path: str, *, retries: int=8, sleep_sec: float=1.5) -> Tuple[bool, Optional[BaseException]]:
    last: Optional[BaseException] = None
    for _ in range(max(1, retries)):
        conn = None
        try:
            conn = connect_sqlite(db_path)
            conn.execute('BEGIN IMMEDIATE')
            conn.execute('ROLLBACK')
            return (True, None)
        except sqlite3.OperationalError as e:
            last = e
            msg = str(e).lower()
            if 'locked' in msg or 'busy' in msg:
                time.sleep(sleep_sec)
                continue
            return (False, e)
        except Exception as e:
            return (False, e)
        finally:
            if conn is not None:
                try:
                    conn.close()
                except Exception:
                    pass
    return (False, last)

def is_lock_error(exc: BaseException) -> bool:
    s = str(exc).lower()
    return 'locked' in s or 'busy' in s
__all__ = ['DEFAULT_DB_FILENAME', 'DB_CONFIG_REL', 'ENV_DB_VAR', 'DB_AUTOPICK_GLOB', 'connect_sqlite', 'resolve_database_path', 'load_database_config', 'find_project_root', 'find_dq_project_root', 'default_db_path', 'discover_database_files', 'autopick_database_path', 'probe_db_writable', 'is_lock_error']