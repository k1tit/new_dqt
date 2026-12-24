from __future__ import annotations

import os
import sqlite3
import sys
import tempfile
import unittest

import pandas as pd

_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if _ROOT not in sys.path:
    sys.path.insert(0, _ROOT)

from core.memory_manager import MemoryManager


def _make_db(path: str) -> str:
    conn = sqlite3.connect(path)
    try:
        conn.execute('CREATE TABLE MVKE (MATNR TEXT, MVGR2 TEXT)')
        conn.execute("INSERT INTO MVKE VALUES ('15002060', '001')")
        conn.commit()
    finally:
        conn.close()
    return path


class ParquetCacheWriteTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.db_path = _make_db(os.path.join(self.tmp.name, 'db_november.db'))
        self.manager = MemoryManager(
            self.db_path,
            use_parquet_cache=True,
            rebuild_parquet_cache=False,
            load_profile='material',
        )
        self.cache_dir = os.path.join(self.tmp.name, 'cache', 'parquet', 'db_november')
        os.makedirs(self.cache_dir, exist_ok=True)
        self.manager._parquet_cache_dir = lambda: self.cache_dir

    def tearDown(self):
        self.tmp.cleanup()

    def test_mixed_mvgr2_is_written_and_read_back(self):
        frame = pd.DataFrame({
            'MATNR': ['15002060', '15002060', '15002060'],
            'VKORG': ['0001', '3600', '3801'],
            'VTWEG': ['01', '02', '02'],
            'MVGR2': ['001', 1, 'A2N'],
        })
        self.manager._save_parquet('MVKE', frame)
        path = self.manager._parquet_path_for_table('MVKE')
        self.assertTrue(os.path.isfile(path))
        self.assertTrue(os.path.isfile(self.manager._fingerprint_path(path)))
        loaded = pd.read_parquet(path, engine=self.manager._parquet_engine)
        values = [str(v) for v in loaded['MVGR2'].tolist()]
        self.assertEqual(values, ['001', '1', 'A2N'])

    def test_category_column_roundtrip(self):
        frame = pd.DataFrame({
            'MATNR': ['15002060', '15002060'],
            'MVGR2': pd.Series(['001', '001'], dtype='category'),
        })
        self.manager._save_parquet('MVKE', frame)
        path = self.manager._parquet_path_for_table('MVKE')
        loaded = pd.read_parquet(path, engine=self.manager._parquet_engine)
        self.assertEqual([str(v) for v in loaded['MVGR2'].tolist()], ['001', '001'])

    def test_cache_dir_follows_database_name(self):
        manager = MemoryManager(
            self.db_path,
            use_parquet_cache=True,
            rebuild_parquet_cache=False,
            load_profile='material',
        )
        cache_dir = manager._parquet_cache_dir()
        self.assertTrue(cache_dir.endswith(os.path.join('cache', 'parquet', 'db_november')))
        self.assertTrue(os.path.isdir(cache_dir))


if __name__ == '__main__':
    unittest.main()
