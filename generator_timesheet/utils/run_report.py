"""Підсумок запуску в терміналі (прохання користувача 28.12.2026: "все на купу;
хочеться чіткий алгоритм - що виявлено, що роблю я, що прошу поправити
інших").

Поки підсумок збирається (with collecting(report)), print_* з
utils/logging_utils.py не виводять повідомлення в консоль, а складають їх у
report.log (друкується, лише якщо робота впала з помилкою). На екрані лишаються
кроки, червоні збої й наприкінці сам підсумок: його пункти додає add()."""

from contextlib import contextmanager
from typing import NamedTuple

FAILED = "failed"  # не вдалося
DONE = "done"  # зроблено програмою
YOURS = "yours"  # зробіть ви
THEIRS = "theirs"  # попросіть інших
WAITING = "waiting"  # поки чекаємо


class Item(NamedTuple):
    section: str
    text: str
    where: str  # де дивитись чи що надіслати - після "->"
    lines: tuple  # рядки під пунктом
    order: int  # місце в розділі: спершу менші, однакові - як додавались
    color: str  # власний колір (звірки підрозділів - фіолетовий); "" - колір розділу


class RunReport:
    def __init__(self):
        self.items = []
        self.log = []

    def copy(self):
        """Продовження підсумку: те, що знайшло отримання файлів з Signal,
        лишається в силі й після повторної генерації."""
        report = RunReport()
        report.items, report.log = list(self.items), list(self.log)
        return report

    def section(self, name):
        return sorted((item for item in self.items if item.section == name), key=lambda item: item.order)


_current = None


@contextmanager
def collecting(report):
    """Помилка посеред роботи - складене друкується, щоб нічого не загубилось."""
    global _current
    previous, _current = _current, report
    try:
        yield report
    except Exception:
        for line in report.log:
            print(line)
        raise
    finally:
        _current = previous


def add(section, text, where="", lines=(), order=0, color=""):
    """Пункт підсумку. Підсумок не збирається (генератор запущено окремо) -
    нічого не робить: там досить самих повідомлень."""
    if _current is not None:
        _current.items.append(Item(section, text, where, tuple(lines), order, color))


def has(*sections):
    """Чи є в підсумку пункти хоч одного з розділів sections."""
    return _current is not None and any(item.section in sections for item in _current.items)


def capture(line):
    """Пише рядок повідомлення в журнал запуску. False - підсумок не
    збирається, тож повідомлення треба друкувати, як звичайно."""
    if _current is None:
        return False
    _current.log.append(line)
    return True
