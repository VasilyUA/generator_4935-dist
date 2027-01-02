"""Обов'язки за схожою посадою. Нова посада бойового підрозділу, якої немає в
джерелах, бере набір такої самої посади іншого підрозділу ("Бойовий медик
взводу А роти Б" → "Бойовий медик взводу В роти Г"): назви підрозділів у тексті
замінюються, а в колонці "Джерело" лишається, звідки текст і що його слід
перевірити."""
import re
from functools import lru_cache

from constants import LINE_UNIT_WORDS, SUBUNIT_WORDS
from content.duties_table import DutySet
from content.positions import compare_key, normalize_dashes

# Означення перед словом-підрозділом: "окремого автомобільного взводу", "навчальної роти".
_ADJECTIVE_RE = re.compile(r"\w(?:ого|ього|ої|ьої)$", re.IGNORECASE)
_DASH = "–"


def _unit_kind(word):
    """Батарея - та сама рота: "командир батареї" і "командир роти" - схожі посади."""
    return "роти" if word == "батареї" else word


@lru_cache(maxsize=None)
def _split_title(title):
    """"Бойовий медик автомобільного взводу роти охорони" → ("бойовий медик",
    [("взводу", "автомобільного взводу"), ("роти", "роти охорони")])."""
    words = normalize_dashes(title).split()
    starts, units = [], []
    for index, word in enumerate(words):
        if index and word.lower() in SUBUNIT_WORDS:
            start = index
            while start - 1 > (units[-1] if units else 0) and _ADJECTIVE_RE.search(words[start - 1]):
                start -= 1
            starts.append(start)
            units.append(index)
    parts = []
    for start, unit, end in zip(starts, units, starts[1:] + [len(words)]):
        part = words[start:end]
        parts.append((words[unit].lower(), " ".join(part[:part.index(_DASH)] if _DASH in part else part)))
    return compare_key(" ".join(words[:starts[0]] if starts else words)), parts


def _likeness(title, other):
    """Що більше, то схожіші: спільний початок назви, спільні слова, менше зайвих слів."""
    words, others = compare_key(title).split(), compare_key(other).split()
    same_start = next((i for i, (a, b) in enumerate(zip(words, others)) if a != b), min(len(words), len(others)))
    return same_start, len(set(words) & set(others)), -len(others)


def find_similar(title, titles):
    """→ найсхожіша назва з titles або None. Схожа - та сама посада в такому
    самому бойовому підрозділі (відділенні, взводі, роті чи батареї)."""
    role, parts = _split_title(title)
    if not parts or parts[0][0] not in LINE_UNIT_WORDS:
        return None
    similar = []
    for other in titles:
        other_role, other_parts = _split_title(other)
        if other_role == role and other_parts and _unit_kind(other_parts[0][0]) == _unit_kind(parts[0][0]):
            similar.append(other)
    return max(similar, key=lambda other: _likeness(title, other)) if similar else None


def _renamed(text, title, other):
    """Назви підрозділів посади other → назви підрозділів посади title."""
    own = {_unit_kind(unit): (unit, name) for unit, name in _split_title(title)[1]}
    names = {}
    for unit, name in _split_title(other)[1]:
        own_unit, own_name = own.get(_unit_kind(unit), (unit, name))
        if name != unit:
            names[name.lower()] = own_name
        if own_unit != unit:
            names[unit] = own_unit
    if not names:
        return text
    pattern = "|".join(re.escape(name) for name in sorted(names, key=len, reverse=True))
    return re.sub(rf"(?<!\w)(?:{pattern})(?!\w)", lambda m: names[m.group().lower()], text, flags=re.IGNORECASE)


def similar_set(duty_set, title, other):
    """Набір посади other, переписаний для посади title."""
    result = DutySet(f"{title} (за аналогією)")
    for section, items in duty_set.sections.items():
        for item in items:
            result.add(section, _renamed(item.text, title, other), f"За аналогією: {other} (перевірити)")
    return result
