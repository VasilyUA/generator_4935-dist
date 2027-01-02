"""Варіанти абзаців, обрані в терміналі перед генерацією БР (user_input.py):
для ЩОДЕННА - таблиця "Тексти підрозділів" (колонка "Варіант"), для ЗАВДАННЯ -
таблиця "Варіанти ЗАВДАННЯ" (номер варіанта або "по черзі", як раніше).

Тут же в ці тексти підставляються позиції ({РОП}, {ПВ} ... - таблиця "Позиції
підрозділів") - лише ті, що діють на дату самого документа (рішення користувача
27.12.2026: після перейменування позицій у документах за дні до нього - колишні
назви). Так і в пункті 6 витягу з ЖБД про вчорашнє БР: у ЖБД перейменовані
позиції з першого ж дня названо по-новому."""
from calendar import monthrange
from contextlib import contextmanager
from datetime import date, timedelta

from constants import (
    PARAGRAPH_MAP_FOR_EXTRACT_VARIANTS, PARAGRAPH_MAP_VARIANTS, POSITIONS, SETTINGS_FILE_NAME, TASK_ORDER_VARIANTS,
)
from utils import settings_book as sb
from utils.date_utils import to_date
from utils.project_settings import (
    NEXT_POSITION_NAMES_HEADER, POSITIONS_BOOK_SHEET, POSITIONS_SHEET, SUBDIVISION_TEXTS_SHEET, TASK_VARIANTS_SHEET,
    TASKS_BOOK_SHEET, expand_positions, expand_task_positions, position_gaps,
)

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


def _with_positions(paragraphs, day):
    where = f"таблиця «{SUBDIVISION_TEXTS_SHEET}»"
    return {key: expand_positions(text, key, POSITIONS, where, to_date(day)) for key, text in paragraphs.items()}


def daily_paragraphs(base, day):
    """Абзаци ЩОДЕННА обраного варіанта (підрозділ без абзацу в ньому - з base,
    варіант 1) з позиціями, що діють на дату документа day."""
    return _with_positions(_overlay(base, PARAGRAPH_MAP_VARIANTS), day)


def daily_extract_paragraphs(base, day):
    """Те саме для витягу з ЖБД (минулий час); day - дата витягу."""
    return _with_positions(_overlay(base, PARAGRAPH_MAP_FOR_EXTRACT_VARIANTS), day)


def tasks_on(tasks, day):
    """Завдання ЗАВДАННЯ [(підрозділ, текст), ...] з позиціями, що діють на дату
    документа day."""
    where = f"таблиця «{TASK_VARIANTS_SHEET}»"
    return [tuple(expand_task_positions(text, POSITIONS, where, to_date(day)) for text in task) for task in tasks]


def daily_fallbacks(variants=None):
    """Підрозділи (ключі), для яких в обраному варіанті ЩОДЕННА немає абзацу -
    у БР буде абзац варіанта 1."""
    variants = PARAGRAPH_MAP_VARIANTS if variants is None else variants
    chosen = _CHOSEN["daily"]
    if chosen == 1 or chosen not in variants:
        return []
    return [key for key, text in variants.get(1, {}).items() if text and not variants[chosen].get(key)]


def _days_text(days):
    """Дні (date) підряд - через дефіс: "01.10-19.10, 25.10"."""
    ranges = []
    for day in days:
        if ranges and day - ranges[-1][1] == timedelta(days=1):
            ranges[-1][1] = day
        else:
            ranges.append([day, day])
    return ", ".join(first.strftime("%d.%m") if first == last else f"{first.strftime('%d.%m')}-{last.strftime('%d.%m')}"
                     for first, last in ranges)


def check_positions(month, year, settings_path=SETTINGS_FILE_NAME):
    """Зупинка з червоним поясненням (sb.stop), якщо на якийсь день місяця для
    напису в текстах ЩОДЕННА чи ЗАВДАННЯ ({ПВ} ...) немає жодної чинної назви -
    документ цього дня не сформувати. Викликається ще до решти питань."""
    month, year = int(month), int(year)
    days = [date(year, month, day) for day in range(1, monthrange(year, month)[1] + 1)]
    texts = [item for variants in (PARAGRAPH_MAP_VARIANTS, PARAGRAPH_MAP_FOR_EXTRACT_VARIANTS)
             for paragraphs in variants.values() for item in paragraphs.items()]
    tasks = [text for variant in TASK_ORDER_VARIANTS for task in variant for text in task]
    gaps = {}
    for (position_type, name), missing in position_gaps(texts, tasks, POSITIONS, days).items():
        gaps.setdefault((position_type, _days_text(missing)), []).append(name)
    if gaps:
        lines = [f"  {position_type} ({', '.join(names)}) - {missing}" for (position_type, missing), names in gaps.items()]
        raise sb.stop(
            f"У таблиці «{POSITIONS_SHEET}» на ці дні {month:02}.{year} немає чинних назв, а вони потрібні в текстах "
            "бойових розпоряджень:\n" + "\n".join(lines),
            (f"Відкрийте {settings_path} в Excel, аркуш «{POSITIONS_BOOK_SHEET}».",
             f"Впишіть назви всіх позицій у ці дні у вільну колонку «{NEXT_POSITION_NAMES_HEADER}», а в її заголовок - "
             "перший день цих назв.",
             f"Якщо такої позиції вже немає - приберіть її з тексту на аркуші «{TASKS_BOOK_SHEET}».",
             "Збережіть файл, закрийте Excel і запустіть програму ще раз."),
        )


def weekly_variant_index(rotation_index):
    """Індекс варіанта ЗАВДАННЯ: по черзі - rotation_index (за датою БР бат), інакше - обраний."""
    chosen = _CHOSEN["weekly"]
    return rotation_index if chosen == ROTATION else chosen - 1
