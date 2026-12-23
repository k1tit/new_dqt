"""Приблизительный прогресс прогона: загрузка, правила, сохранение ошибок, Excel-отчёт."""

from __future__ import annotations

import sys
import threading
import time


PHASES = (
    ('load', 'загрузка', 0.12),
    ('check', 'проверка', 0.63),
    ('save', 'сохранение ошибок', 0.20),
    ('report', 'отчёт', 0.05),
)
PHASE_INDEX = {name: idx for idx, (name, _label, _weight) in enumerate(PHASES)}
PHASE_LABEL = {name: label for name, label, _weight in PHASES}
PHASE_WEIGHT = {name: weight for name, _label, weight in PHASES}
BAR_WIDTH = 28


def format_duration(seconds):
    total = max(0, int(round(float(seconds or 0))))
    hours, rem = divmod(total, 3600)
    minutes, secs = divmod(rem, 60)
    if hours:
        return f'{hours}ч {minutes:02d}м'
    if minutes:
        return f'{minutes}м {secs:02d}с'
    return f'{secs}с'


def render_bar(fraction, width=BAR_WIDTH):
    frac = min(1.0, max(0.0, float(fraction or 0.0)))
    filled = int(round(width * frac))
    filled = min(width, max(0, filled))
    return '#' * filled + '.' * (width - filled)


class RunProgress:
    def __init__(self, title='отчёт'):
        self.title = str(title or 'отчёт').strip() or 'отчёт'
        self._lock = threading.Lock()
        self._started = time.time()
        self._phase = 'load'
        self._phase_done = 0
        self._phase_total = 1
        self._detail = ''
        self._finished = False
        self._last_line = ''

    def start(self, detail=''):
        with self._lock:
            self._started = time.time()
            self._phase = 'load'
            self._phase_done = 0
            self._phase_total = 1
            self._detail = str(detail or '')
            self._finished = False
            self._emit_locked(force=True)

    def set_phase(self, phase, total=1, detail=''):
        name = str(phase or '').strip().lower()
        if name not in PHASE_INDEX:
            return
        with self._lock:
            if self._finished:
                return
            current_idx = PHASE_INDEX.get(self._phase, 0)
            next_idx = PHASE_INDEX[name]
            if next_idx > current_idx:
                self._phase_done = self._phase_total
            self._phase = name
            self._phase_total = max(1, int(total or 1))
            self._phase_done = 0
            self._detail = str(detail or '')
            self._emit_locked(force=True)

    def update(self, done, total=None, detail=''):
        with self._lock:
            if self._finished:
                return
            if total is not None:
                self._phase_total = max(1, int(total or 1))
            self._phase_done = min(self._phase_total, max(0, int(done or 0)))
            if detail:
                self._detail = str(detail)
            self._emit_locked()

    def note(self, detail=''):
        with self._lock:
            if self._finished:
                return
            if detail:
                self._detail = str(detail)
            self._emit_locked(force=True)

    def advance(self, step=1, detail=''):
        with self._lock:
            if self._finished:
                return
            self._phase_done = min(self._phase_total, self._phase_done + max(0, int(step or 0)))
            if detail:
                self._detail = str(detail)
            self._emit_locked()

    def complete_phase(self, detail=''):
        with self._lock:
            if self._finished:
                return
            self._phase_done = self._phase_total
            if detail:
                self._detail = str(detail)
            self._emit_locked(force=True)

    def finish(self, detail='готово'):
        with self._lock:
            self._phase = 'report'
            self._phase_total = 1
            self._phase_done = 1
            self._detail = str(detail or 'готово')
            self._finished = True
            self._emit_locked(force=True)

    def fraction(self):
        with self._lock:
            return self._fraction_locked()

    def _fraction_locked(self):
        if self._finished:
            return 1.0
        done = 0.0
        current_idx = PHASE_INDEX.get(self._phase, 0)
        for idx, (name, _label, weight) in enumerate(PHASES):
            if idx < current_idx:
                done += weight
            elif idx == current_idx:
                part = self._phase_done / float(self._phase_total or 1)
                done += weight * min(1.0, max(0.0, part))
        return min(1.0, max(0.0, done))

    def _eta_locked(self, fraction):
        elapsed = time.time() - self._started
        if fraction <= 0.02 or elapsed < 3:
            return 'оценка после первых шагов'
        remain = elapsed * (1.0 - fraction) / fraction
        return f'осталось ~{format_duration(remain)}'

    def _emit_locked(self, force=False):
        fraction = self._fraction_locked()
        percent = fraction * 100.0
        label = PHASE_LABEL.get(self._phase, self._phase)
        elapsed = format_duration(time.time() - self._started)
        eta = 'готово' if self._finished else self._eta_locked(fraction)
        detail = self._detail.strip()
        counts = f'{self._phase_done}/{self._phase_total}'
        line = (
            f'[ПРОГРЕСС] {self.title} |{render_bar(fraction)}| {percent:5.1f}% | '
            f'{label} {counts}'
        )
        if detail:
            line += f' | {detail}'
        line += f' | прошло {elapsed} | {eta}'
        if not force and line == self._last_line:
            return
        self._last_line = line
        print(line, flush=True)
        try:
            sys.stdout.flush()
        except Exception:
            pass
