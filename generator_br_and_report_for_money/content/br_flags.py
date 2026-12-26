"""Список "Завжди в БР" книги налаштувань (аркуш "БР і ЗАВДАННЯ") - люди, які
мають бути в усіх БР і в дні статусу невиплати (Задув, СЗЧ ...), коли вони все
одно на позиціях (рішення користувача; таких людей мало, тож це список у
книзі, а не колонка ОБЛІК.xlsx):

- щоденне БР і щоденний витяг з ЖБД - людина в абзаці свого підрозділу і в ці
  дні, і рядок не прибирається через "статус невиплати почався цього місяця"
  (content/money_report_helpers.py::_exclude_by_szch_started_this_month);
- БР "вхід вихід" - у ці дні людина ніби лишається там, де була (100/70/170),
  тож входу чи виходу через них немає (content/entry_exit.py).

Рапорт на додаткову винагороду список не змінює. Прапорець категорії
"Генерувати БР" книги налаштувань (напр. РТГр) - окремий, його це не стосується."""
from constants import ALWAYS_IN_BR
from content.entry_exit import pib_key


def always_in_br_keys(names=None):
    """{pib_key(ПІБ)} списку names (за замовчуванням - зі списку книги)."""
    return {key for name in (ALWAYS_IN_BR if names is None else names) if (key := pib_key(name))}


def always_in_br(row, names=None):
    """Чи людина рядка ОБЛІК.xlsx - у списку "Завжди в БР"."""
    key = pib_key(row.get("ПІБ"))
    return bool(key) and key in always_in_br_keys(names)
