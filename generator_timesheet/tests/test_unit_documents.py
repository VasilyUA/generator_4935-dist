"""Пошук людини серед розпізнаних слів скану (вигадані ПІБ)."""

import pytest

from content.ocr_engine import OcrBox
from content.unit_documents import PersonIndex, make_person

OWN = "ПЕРШЕНКО Бравий Альфович"
# Прізвище схоже на ім'я OWN ("бравик" ~ "бравий" = 0.83).
OTHER = "БРАВИК Чарлі Зулуйович"
THIRD = "ТРЕТІЙ Чарлі Третьович"
_HEIGHT = 40


def _row(y, *words, scores=None):
    """Слова одного рядка скану зліва направо; scores - {номер слова: оцінка OCR}."""
    boxes, x = [], 100
    for number, word in enumerate(words):
        width = 30 * len(word)
        boxes.append(OcrBox(word, x, y - _HEIGHT / 2, x + width, y + _HEIGHT / 2, (scores or {}).get(number, 0.95)))
        x += width + 20
    return boxes


def _found(index, words):
    return {person.pib: (box.text, round(score, 2)) for person, box, score in index.find_in_words(words)}


def test_surname_and_name_in_two_lines_of_a_cell_are_one_person():
    index = PersonIndex([make_person(OWN)])

    found = _found(index, _row(100, "ПЕРШЕНКО") + _row(140, "Бравий", "Альфович"))

    assert found == {OWN: ("ПЕРШЕНКО", 3.0)}


def test_unsure_surname_is_matched_by_name_and_patronymic_right_after_it():
    index = PersonIndex([make_person(OWN), make_person(OTHER), make_person(THIRD)])
    # Реальний випадок зі скану відомості: прізвище прочитано непевно й з
    # іншою першою літерою (Н замість П), ім'я й по батькові - точно. Рядком
    # вище - "Чарлі": ім'я "Бравий" схоже на прізвище OTHER лише на 0.83, а
    # поруч - лише його ім'я, без по батькові, тож OTHER тут немає.
    words = _row(100, *THIRD.split()) + _row(160, "НЕРШЕНКИ", "Бравий", "Альфович", scores={0: 0.66})

    found = _found(index, words)

    assert found[OWN][0] == "НЕРШЕНКИ" and OTHER not in found
    assert found[THIRD] == ("ТРЕТІЙ", 3.0)


def test_confidently_read_or_different_surname_is_another_person():
    index = PersonIndex([make_person(OWN)])

    # Прочитано впевнено - отже, це справді інше прізвище.
    assert _found(index, _row(160, "НЕРШЕНКИ", "Бравий", "Альфович")) == {}
    # Непевно, але зовсім не схоже - однакові ім'я й по батькові не рятують.
    assert _found(index, _row(160, "ПЕТРУК", "Бравий", "Альфович", scores={0: 0.5})) == {}
    # Ім'я й по батькові - не одразу за прізвищем в одному рядку.
    assert _found(index, _row(160, "НЕРШЕНКИ", scores={0: 0.5}) + _row(200, "Бравий", "Альфович")) == {}


@pytest.mark.parametrize("lines", [1, 2], ids=["one-line", "two-lines"])
def test_surname_with_two_letters_swapped_is_the_same_person(lines):
    """Реальний випадок (скан відомості): OCR переставив дві сусідні літери
    короткого прізвища, тож схожість лише 0.75. Ім'я й по батькові мають бути
    майже точні."""
    index = PersonIndex([make_person("КЛЕН Петро Петрович")])
    if lines == 1:
        words = _row(100, "КЛНЕ", "Петро", "Петрович")
    else:
        words = _row(100, "КЛНЕ") + _row(140, "Петро", "Петрович")

    assert set(_found(index, words)) == {"КЛЕН Петро Петрович"}
    # Інше по батькові - інша людина.
    assert _found(index, _row(100, "КЛНЕ", "Петро", "Павлович")) == {}


def test_inexact_surname_needs_both_name_and_patronymic():
    """Реальний випадок (рапорт-скан, 17.12.2026): інше прізвище, схоже на
    прізвище людини з ОБЛІК на 0.8, і слово сусіднього рядка, схоже на її
    ім'я, - це не вона."""
    index = PersonIndex([make_person(OWN)])

    # "ПЕРШЕНКА" ~ "ПЕРШЕНКО" = 0.88: поруч лише схоже ім'я - не збіг.
    assert _found(index, _row(100, "ПЕРШЕНКА", "Зулу", "Зулуйович") + _row(180, "Бравик")) == {}
    # Ім'я й по батькові обидва поруч (клітинка у два рядки) - збіг.
    assert OWN in _found(index, _row(100, "ПЕРШЕНКА") + _row(140, "Бравий", "Альфович"))
    # Майже точне прізвище ("ПЕРШЕНК" = 0.93) - досить одного імені, як і раніше.
    assert OWN in _found(index, _row(100, "ПЕРШЕНК") + _row(140, "Бравий"))


@pytest.mark.parametrize("words", [
    ("ПЕРШЕНКО", "БравийАльфомЙч"),
    ("ПЕРШЕНКОБравийАльфович",),
    ("ПЕРШЕНКОБравий", "Альфович"),
], ids=["name-with-patronymic-misread", "whole-name", "surname-with-name"])
def test_name_glued_by_ocr_is_still_the_person(words):
    """Реальний баг (скани відомості, 20.12 і 24.12.2026): розпізнавання злило
    слова ПІБ, рядок пішов у "Перевірте вручну", а людину, яка у відомості є,
    показало як "Немає у відомості підрозділу". Праворуч від ПІБ - позначки
    днів, рядком нижче - інша людина."""
    index = PersonIndex([make_person(OWN), make_person(OTHER), make_person(THIRD)])

    found = _found(index, _row(100, *words, "BOn", "BOn") + _row(300, *THIRD.split(), "BOn"))

    assert set(found) == {OWN, THIRD}
    assert found[OWN][0] == words[0]


@pytest.mark.parametrize("words", [
    ("ПЕТРУКБравийАльфович",),
    ("ПЕТРУК", "БравийАльфович"),
    ("ПЕРШЕНКОЧарліЗулуйович",),
    ("ПЕРШЕНКО", "ЧарліЗулуйович"),
], ids=["other-surname-glued", "other-surname", "other-names-glued", "other-names"])
def test_glued_name_of_another_person_is_not_a_match(words):
    index = PersonIndex([make_person(OWN)])

    assert _found(index, _row(100, *words, "BOn", "BOn")) == {}
