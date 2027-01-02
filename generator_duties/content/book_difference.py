"""Чим відрізняються книги (constants.OFFICIAL_DUTY_STARTS): «Функціональні» -
робота за фахом на цьому місці, «Посадові» - вимоги самої посади. Один і той
самий пункт обов'язків має бути лише в одній з них."""
import re

from constants import OFFICIAL_DUTY_STARTS, SAME_DUTIES_SHARE, SECTION_DUTIES, SHEET_FUNCTIONAL, SHEET_JOB
from content.duties_table import is_to_fill
from content.positions import compare_key

_JOB_DUTIES_RE = re.compile(r"\b(п)осадов(і|их|им|ими)(?=\s+обов)", re.IGNORECASE)


def is_official(text):
    """Чи це службовий пункт: керівництво, дисципліна, облік, взаємодія…"""
    return compare_key(text).startswith(OFFICIAL_DUTY_STARTS)


def split_duties(texts):
    """Обов'язки одним списком → (для «Функціональних», для «Посадових»)."""
    return [text for text in texts if not is_official(text)], [text for text in texts if is_official(text)]


def functional_wording(text):
    """"При виконанні посадових обов'язків" → "… функціональних обов'язків":
    у книзі функціональних обов'язків вони так і називаються."""
    return _JOB_DUTIES_RE.sub(lambda m: ("Ф" if m.group(1).isupper() else "ф") + "ункціональн" + m.group(2), text)


def _duties(table, sheet, row):
    duty_set = table.set_for(sheet, row.sets.get(sheet, ""))
    items = duty_set.sections.get(SECTION_DUTIES, []) if duty_set else []
    return {compare_key(item.text) for item in items if not is_to_fill(item.text)}


def positions_with_same_duties(table, positions):
    """Посади штату, у яких половина чи більше пунктів обов'язків (від коротшого
    списку) однакові в обох книгах. → [назва]"""
    titles = []
    for position in positions:
        row = table.position(position.key)
        if row is None:
            continue
        functional, job = _duties(table, SHEET_FUNCTIONAL, row), _duties(table, SHEET_JOB, row)
        shorter = min(len(functional), len(job))
        if shorter and len(functional & job) >= shorter * SAME_DUTIES_SHARE:
            titles.append(position.title)
    return titles


def difference_warnings(table, positions):
    """Рядки для файлу перевірки."""
    titles = positions_with_same_duties(table, positions)
    if not titles:
        return []
    return [f"Однакові обов'язки в обох книгах ({len(titles)} посад). Лишіть кожен пункт лише в одному наборі: роботу за "
            f"фахом - на аркуші «{SHEET_FUNCTIONAL}», керівництво, дисципліну, облік, взаємодію - на аркуші «{SHEET_JOB}»: "
            + "; ".join(titles)]
