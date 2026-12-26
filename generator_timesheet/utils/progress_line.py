"""Рядок ходу тривалої дії в консолі: смуга, скільки зроблено з усього і
скільки приблизно ще чекати.

Рядок перемальовується на місці ("\\r"), тож у консолі нічого не
лишається: finish() стирає його, і далі друкуються лише підсумки. Поки
триває один крок (розпізнавання скану - до 20 с), рядок щопівсекунди
крутить "|/-\\" і зменшує "лишилось ~N с", щоб було видно, що програма
працює. Не в консолі (вивід у файл, тести) - нічого не друкує.

Лише ASCII й кирилиця: консоль користувача буває в cp1251 (див.
utils/logging_utils.py)."""

import shutil
import sys
import threading
import time

from colorama import Style

_BAR_WIDTH = 20
_TICK_SECONDS = 0.5
_SPINNER = "|/-\\"


def format_wait(seconds):
    """Скільки ще чекати: None - ще невідомо (немає жодного заміру)."""
    if seconds is None:
        return "оцінюю час"
    seconds = int(round(seconds))
    if seconds <= 0:
        return "майже готово"
    minutes, seconds = divmod(seconds, 60)
    if not minutes:
        return f"лишилось ~{seconds} с"
    return f"лишилось ~{minutes} хв {seconds} с" if seconds else f"лишилось ~{minutes} хв"


def render(title, done, total, remaining, spin=""):
    filled = round(_BAR_WIDTH * done / total) if total else _BAR_WIDTH
    bar = "#" * filled + "-" * (_BAR_WIDTH - filled)
    prefix = f"{spin} " if spin else ""
    return f"{prefix}{title}: [{bar}] {done}/{total}, {format_wait(remaining)}"


class Eta:
    """Оцінка, скільки ще чекати: для кожного виду кроків - середній час уже
    зроблених, помножений на кількість тих, що лишились (кроки бувають дуже
    різні: копія файлу - мить, розпізнавання скану - секунди). None, поки
    для якогось виду, де ще є кроки, немає жодного заміру."""

    def __init__(self, left_by_kind):
        self.left = dict(left_by_kind)
        self.spent = {kind: [] for kind in self.left}

    def done(self, kind, seconds):
        self.spent[kind].append(seconds)
        self.left[kind] -= 1

    def remaining(self):
        total = 0.0
        for kind, left in self.left.items():
            if left <= 0:
                continue
            if not self.spent[kind]:
                return None
            total += left * sum(self.spent[kind]) / len(self.spent[kind])
        return total


def read_with_progress(items, progress):
    """Перебирає items (файли, які читаються по черзі) і після кожного
    повідомляє progress(зроблено, усього, скільки ще секунд чи None) -
    за середнім часом уже прочитаних. progress None - просто перебір."""
    items = list(items)
    eta = Eta({"item": len(items)})
    if progress:
        progress(0, len(items), None)
    for number, item in enumerate(items, start=1):
        started = time.monotonic()
        yield item
        eta.done("item", time.monotonic() - started)
        if progress:
            progress(number, len(items), eta.remaining())


class ProgressLine:
    """with ProgressLine("Заголовок") as line: дія(progress=line.show).
    show(done, total, remaining) - новий стан; finish() (чи вихід з with) -
    стерти рядок. color - колір рядка (напр. logging_utils.PURPLE), порожньо -
    звичайний колір консолі."""

    def __init__(self, title, stream=None, color=""):
        self.title = title
        self.color = color
        self.stream = stream or sys.stdout
        isatty = getattr(self.stream, "isatty", None)
        self.enabled = bool(isatty and isatty())
        self._lock = threading.Lock()
        self._state = None  # (done, total, remaining, коли показано)
        self._width = 0
        self._ticks = 0
        self._stop = threading.Event()
        self._thread = None

    def show(self, done, total, remaining=None):
        if not self.enabled:
            return
        with self._lock:
            self._state = (done, total, remaining, time.monotonic())
            self._draw()
        if self._thread is None:
            self._thread = threading.Thread(target=self._tick, daemon=True)
            self._thread.start()

    def _tick(self):
        while not self._stop.wait(_TICK_SECONDS):
            with self._lock:
                if self._state is not None:
                    self._ticks += 1
                    self._draw()

    def _draw(self):
        done, total, remaining, shown_at = self._state
        if remaining is not None:
            remaining = max(remaining - (time.monotonic() - shown_at), 0.0)
        text = render(self.title, done, total, remaining, _SPINNER[self._ticks % len(_SPINNER)])
        # Довший за вікно рядок переноситься, і "\r" його вже не перемалює.
        text = text[:max(shutil.get_terminal_size((80, 20)).columns - 1, 20)]
        painted = f"{self.color}{text}{Style.RESET_ALL}" if self.color else text
        self.stream.write("\r" + painted + " " * max(self._width - len(text), 0))
        self.stream.flush()
        self._width = len(text)

    def finish(self):
        self._stop.set()
        if self._thread is not None:
            self._thread.join()
            self._thread = None
        with self._lock:
            if self._width:
                self.stream.write("\r" + " " * self._width + "\r")
                self.stream.flush()
            self._state = None
            self._width = 0

    def __enter__(self):
        return self

    def __exit__(self, *_exc):
        self.finish()
        return False
