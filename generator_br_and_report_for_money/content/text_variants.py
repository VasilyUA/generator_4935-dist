"""Варіанти абзаців, обрані в терміналі перед генерацією БР (user_input.py):
для ЩОДЕННА - таблиця "Тексти підрозділів" (колонка "Варіант"), для ЗАВДАННЯ -
таблиця "Варіанти ЗАВДАННЯ" (номер варіанта або "по черзі", як раніше)."""
from contextlib import contextmanager

from constants import PARAGRAPH_MAP_FOR_EXTRACT_VARIANTS, PARAGRAPH_MAP_VARIANTS, TASK_ORDER_VARIANTS

# ЗАВДАННЯ "по черзі": кожне БР бат місяця - наступний варіант (utils/date_utils.py::get_bat_period_and_variant).
ROTATION = 0
_CHOSEN = {"daily": 1, "weekly": ROTATION}


def daily_variant_numbers(variants=None):
    """Номери варіантів ЩОДЕННА, де є хоч один абзац."""
    variants = PARAGRAPH_MAP_VARIANTS if variants is None else variants
    return [number for number, texts in sorted(variants.items()) if any(texts.values())]


def weekly_variant_numbers(variants=None):
    """Номери заповнених варіантів ЗАВДАННЯ (1 - перший рядок таблиці)."""
    variants = TASK_ORDER_VARIANTS if variants is None else variants
    return [index + 1 for index, tasks in enumerate(variants) if tasks]


@contextmanager
def text_variants_in_use(daily=1, weekly=ROTATION):
    """На час генерації: daily - варіант ЩОДЕННА, weekly - варіант ЗАВДАННЯ
    (ROTATION - по черзі)."""
    previous = dict(_CHOSEN)
    _CHOSEN.update(daily=daily or 1, weekly=weekly or ROTATION)
    try:
        yield
    finally:
        _CHOSEN.update(previous)


def chosen_daily_variant():
    return _CHOSEN["daily"]


def _overlay(base, variants):
    chosen = _CHOSEN["daily"]
    if chosen == 1 or chosen not in variants:
        return base
    return {**base, **variants[chosen]}


def daily_paragraphs(base):
    """Абзаци ЩОДЕННА обраного варіанта; підрозділ без абзацу в ньому - з base (варіант 1)."""
    return _overlay(base, PARAGRAPH_MAP_VARIANTS)


def daily_extract_paragraphs(base):
    """Те саме для витягу з ЖБД (минулий час)."""
    return _overlay(base, PARAGRAPH_MAP_FOR_EXTRACT_VARIANTS)


def daily_fallbacks(variants=None):
    """Підрозділи (ключі), для яких в обраному варіанті ЩОДЕННА немає абзацу -
    у БР буде абзац варіанта 1."""
    variants = PARAGRAPH_MAP_VARIANTS if variants is None else variants
    chosen = _CHOSEN["daily"]
    if chosen == 1 or chosen not in variants:
        return []
    return [key for key, text in variants.get(1, {}).items() if text and not variants[chosen].get(key)]


def weekly_variant_index(rotation_index):
    """Індекс варіанта ЗАВДАННЯ: по черзі - rotation_index (за датою БР бат), інакше - обраний."""
    chosen = _CHOSEN["weekly"]
    return rotation_index if chosen == ROTATION else chosen - 1
