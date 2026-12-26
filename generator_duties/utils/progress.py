"""Індикатор поступу в консолі: смуга, відсотки, поточний етап, скільки
минуло і скільки ще лишилось (приблизно).

Рядок перемальовується на місці ("\\r") окремим потоком кожні півсекунди -
тож час іде й тоді, коли програма чекає на Word (один виклик COM триває
до 10 с і сам поступу не повідомляє). Оцінка "лишилось" - за швидкістю
досі: частка зробленого (у вагах етапів) → увесь час → мінус те, що минуло."""
import shutil
import sys
import threading
import time

_FILLED = "█"
_EMPTY = "░"
_BAR_WIDTH = 20
_INTERVAL = 0.5


def format_duration(seconds):
    seconds = max(int(round(seconds)), 0)
    minutes, seconds = divmod(seconds, 60)
    return f"{minutes}:{seconds:02d}"


class NoProgress:
    """Заглушка: нічого не показує (тести, виклики без консолі)."""

    def update(self, label, done):
        pass


class Progress:
    """total - загальна вага всіх етапів; update(label, done) - поточний етап
    і скільки ваги вже зроблено (від початку, не приріст; назад не йде).
    Використання: with Progress(total) as progress: … progress.update(…)."""

    def __init__(self, total, stream=None, clock=time.monotonic, interval=_INTERVAL):
        self.total = max(float(total), 1.0)
        self.stream = stream or sys.stdout
        self.clock = clock
        self.interval = interval
        self.label = ""
        self.done = 0.0
        self._started = clock()
        self._last_change = self._started
        self._lock = threading.Lock()
        self._stop = threading.Event()
        self._thread = None
        self._width = 0

    def __enter__(self):
        self._started = self._last_change = self.clock()
        self._draw()
        if self.interval:
            self._thread = threading.Thread(target=self._tick, daemon=True)
            self._thread.start()
        return self

    def __exit__(self, exc_type, exc, tb):
        self._stop.set()
        if self._thread is not None:
            self._thread.join()
        if exc_type is None:
            self.done = self.total
        self._draw(final=True)
        self.stream.write("\n")
        self.stream.flush()
        return False

    def update(self, label, done):
        with self._lock:
            self.label = label
            if done > self.done:
                self.done = min(float(done), self.total)
                self._last_change = self.clock()
        self._draw()

    def _tick(self):
        while not self._stop.wait(self.interval):
            self._draw()

    def remaining(self, now=None):
        """Скільки секунд ще лишилось (приблизно) або None - ще нема з чого рахувати."""
        now = self.clock() if now is None else now
        if self.done <= 0:
            return None
        spent = self._last_change - self._started
        expected_total = spent * self.total / self.done
        return max(expected_total - (now - self._started), 0.0)

    def line(self, final=False):
        now = self.clock()
        share = self.done / self.total
        filled = int(round(share * _BAR_WIDTH))
        bar = _FILLED * filled + _EMPTY * (_BAR_WIDTH - filled)
        elapsed = format_duration(now - self._started)
        if final:
            tail = f"готово за {elapsed}" if self.done >= self.total else f"зупинено ({elapsed})"
            return f"[{bar}] {share:4.0%}  {tail}"
        remaining = self.remaining(now)
        if remaining is None:
            left = "ще: рахую…"
        elif remaining < 1:
            left = "майже готово"
        else:
            left = f"ще ~{format_duration(remaining)}"
        return f"[{bar}] {share:4.0%}  минуло {elapsed} · {left}  {self.label}"

    def _draw(self, final=False):
        with self._lock:
            text = self.line(final)
            # Рядок, ширший за консоль, перенісся б - і "\r" вже не повернув би на його початок.
            limit = max(shutil.get_terminal_size((100, 20)).columns - 1, 20)
            if len(text) > limit:
                text = text[:limit - 1] + "…"
            padding = " " * max(self._width - len(text), 0)
            self._width = len(text)
            self.stream.write("\r" + text + padding)
            self.stream.flush()
