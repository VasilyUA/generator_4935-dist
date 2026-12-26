"""Що вирішила ВЛК - з тексту книг addons (ЦВС - "Рішення влк", book61 -
"Діагноз при виписці, результат ВЛК").

Лікування понад 4 місяці оплачується лише за висновком "потребує тривалого
лікування протягом N календарних днів" (content/payment_eligibility.py;
рішення користувача 25.12.2026). У книгах його пишуть по-різному: "потребує
лікування протягом 120 календарних днів", "вп за станом здоров`я на 30 діб +
потребує тривалого лікування на 120 діб", з описками ("ліування") і латинськими
літерами замість українських. Інші рішення строку тривалого лікування не
дають: відпустка для лікування на N діб, реабілітація, звільнення від
обов'язків, "потребує стаціонарного лікування (лікування у в/ч ...) на строк не
менше N діб", придатність."""

import re

from content.ocr_engine import fold

# Усі шаблони - для тексту після fold: малі літери, "і" -> "и", "ї" -> "й",
# "є" -> "е", без апострофів.
_DAYS = r"(\d{1,3})(?:\s?-?\s?ти)?\s*(?:\([^)]*\)\s*)?(?:календарн\w*\s*)?(?:диб|доб|дн|ден)"
_TERM = r"(?:строком|термином)"
_DURING = r"(?:протягом|в?продовж|упродовж)"
# "тривалого лікування ... N днів" - будь-як у межах тієї самої частини речення
# (кома перед "протягом" чи "строком" її не закінчує).
_LONG_TREATMENT_RE = re.compile(rf"тривал\w*\s+л\w+я\b(?:\s*,(?=\s*(?:{_DURING}|{_TERM})\b))?([^.,;+]*)")
_DAYS_RE = re.compile(_DAYS)
# Без слова "тривалого" - лише "потребує лікування протягом (на, строком на) N днів" підряд.
_TREATMENT_RE = re.compile(rf"потребу\w*\s+л\w+я,?\s+(?:{_TERM}\s+)?(?:(?:{_DURING}|на)\s+)?{_DAYS}")

_NOT_WOUND_RE = re.compile(
    r"\bне\s+(?:по\s+)?п[ао]р[ао]нен\w*|соматичн\w*|зв\W?язку\s+з\s+хворобою|\bпо\s+хвороби\b")
_WOUND_RE = re.compile(r"п[ао]р[ао]нен")

# Рішення в тексті, де перед ним діагноз: з першого з цих слів.
_DECISION_START_RE = re.compile(
    r"потребу|(?:не\s?|обмежено\s+)?придатн|звільнен|реабіліт|\bвп\b|відпустк", re.IGNORECASE)
_TEXT_LIMIT = 200


def treatment_days(text):
    """Скільки днів тривалого лікування дала ВЛК; None - такого рішення немає
    чи строк не вказано (needs_long_treatment)."""
    folded = fold(text)
    found = [days for rest in _LONG_TREATMENT_RE.findall(folded) for days in _DAYS_RE.findall(rest)[:1]]
    found += _TREATMENT_RE.findall(folded)
    return max(map(int, found), default=None)


def needs_long_treatment(text):
    """Чи сказано "потребує тривалого лікування" (хоч би й без строку)."""
    return treatment_days(text) is not None or bool(_LONG_TREATMENT_RE.search(fold(text)))


def is_wound(*texts):
    """True - у текстах сказано про поранення, False - що це не поранення
    ("не по пораненню", "соматичний", "у зв'язку з хворобою"), None - не
    сказано нічого."""
    folded = " ".join(fold(text) for text in texts if isinstance(text, str))
    if _WOUND_RE.search(_NOT_WOUND_RE.sub(" ", folded)):
        return True
    return False if _NOT_WOUND_RE.search(folded) else None


def decision_text(text):
    """Саме рішення одним рядком - без діагнозу перед ним (book61), не довше
    за _TEXT_LIMIT знаків."""
    line = " ".join(text.split()) if isinstance(text, str) else ""
    start = _DECISION_START_RE.search(line)
    line = line[start.start():] if start else line
    return line if len(line) <= _TEXT_LIMIT else line[:_TEXT_LIMIT].rstrip() + "…"


def read_decision(text, *wound_notes):
    """Поля висновку ВЛК для payment_eligibility: "treatment_days",
    "long_treatment", "wound" (за рішенням і wound_notes - колонками, де пишуть
    причину) і "text"."""
    return {
        "treatment_days": treatment_days(text), "long_treatment": needs_long_treatment(text),
        "wound": is_wound(text, *wound_notes), "text": decision_text(text),
    }
