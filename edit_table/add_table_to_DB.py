"""Короткий запуск add_table.py: тот же сценарий загрузки папки db в базу."""

import os
import py_compile
import runpy
import sys
_SCRIPT = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'add_table.py')
if not os.path.isfile(_SCRIPT):
    print(f'ОШИБКА: не найден {_SCRIPT}')
    sys.exit(1)
try:
    py_compile.compile(_SCRIPT, doraise=True)
except py_compile.PyCompileError as exc:
    print(f'ОШИБКА: {_SCRIPT} не запускается.')
    print(exc.msg)
    sys.exit(1)
runpy.run_path(_SCRIPT, run_name='__main__')