"""Відомість РОП-ВОП зі скану: голосування схожих клітинок і справжнє
розпізнавання намальованої таблиці з легким нахилом (пропускається, якщо
розпізнавання недоступне). ПІБ вигадані."""

import os

import numpy as np
import pytest
from PIL import Image, ImageDraw, ImageFont

import content.ocr_engine as ocr
import content.schedule_grid_ocr as grid
from content.unit_documents import make_person

_FONT_PATH = "C:/Windows/Fonts/arial.ttf"
_PEOPLE = ["ПЕРШИЙ Перший Перший", "ДРУГИЙ Другий Другий", "ТРЕТІЙ Третій Третій", "ЧЕТВЕРТИЙ Четвертий Четвертий"]
_DAYS = 12


def _cell(reading, feature):
    vector = np.array(feature, dtype=np.float32)
    return grid._Cell("ключ", 1, "", reading, vector / np.linalg.norm(vector))


def test_similar_cells_vote_for_one_mark():
    cells = grid.label_cells([
        _cell("воп", [1, 0, 0]), _cell("вол", [0.98, 0.05, 0]), _cell("", [0.97, 0.1, 0]),
        _cell("роп", [0, 1, 0]),
        _cell("", [0, 0, 1]),
    ])

    assert [cell.label for cell in cells] == ["воп", "воп", "воп", "роп", None]


def test_mark_of_tolerates_one_slip_but_not_noise():
    assert grid.mark_of("воп") == "воп" and grid.mark_of("роп") == "роп"
    assert grid.mark_of("рол") == "роп" and grid.mark_of("x".replace("x", "х")) == "х"
    assert grid.mark_of("") is None and grid.mark_of("абвгд") is None


def _expected_marks():
    pattern = {0: "воп", 1: "роп", 2: "воп", 3: "х"}
    marks = {}
    for index, pib in enumerate(_PEOPLE):
        for day in range(1, _DAYS + 1):
            if (day + index) % 3:
                marks[(make_person(pib).key, day)] = pattern[(day + index) % 4]
    return marks


def _without_crosses(marks):
    return {key: mark for key, mark in marks.items() if mark != "х"}


def _draw_statement(path, angle):
    """Таблиця, як у відомості: № | ПІБ | дні 01.._DAYS; рядок невідомої
    людини з позначками - для ручної перевірки; підпис під таблицею."""
    image = Image.new("RGB", (3508, 2480), "white")
    draw = ImageDraw.Draw(image)
    title = ImageFont.truetype(_FONT_PATH, 44)
    text = ImageFont.truetype(_FONT_PATH, 34)
    draw.text((900, 150), "ВІДОМІСТЬ РОП-ВОП за грудень 2026 року", fill="black", font=title)
    columns = [200, 300, 1150] + [1150 + 110 * (day + 1) for day in range(_DAYS)]
    rows = [400, 520] + [520 + 100 * (index + 1) for index in range(len(_PEOPLE) + 1)]
    for x in columns:
        draw.line([(x, rows[0]), (x, rows[-1])], fill="black", width=4)
    for y in rows:
        draw.line([(columns[0], y), (columns[-1], y)], fill="black", width=4)
    draw.text((215, 440), "№", fill="black", font=text)
    draw.text((320, 440), "Прізвище, ім'я, по батькові", fill="black", font=text)
    for day in range(1, _DAYS + 1):
        draw.text((columns[day + 1] + 30, 440), f"{day:02d}", fill="black", font=text)
    marks = _expected_marks()
    names = _PEOPLE + ["НЕВІДОМИЙ Новий Новенький"]
    for index, pib in enumerate(names):
        top = rows[index + 1] + 30
        draw.text((230, top), str(index + 1), fill="black", font=text)
        draw.text((320, top), pib, fill="black", font=text)
        for day in range(1, _DAYS + 1):
            mark = marks.get((make_person(pib).key, day)) if index < len(_PEOPLE) else ("воп" if day < 3 else None)
            if mark:
                draw.text((columns[day + 1] + 22, top), mark, fill="black", font=text)
    draw.text((320, rows[-1] + 120), "Командир роти капітан П'ЯТИЙ П'ятий П'ятий", fill="black", font=text)
    image.rotate(angle, expand=False, fillcolor="white").save(path)


def test_marks_are_read_from_a_slightly_skewed_scan(tmp_path):
    reason = ocr.ocr_unavailable_reason()
    if reason:
        pytest.skip(reason)
    if not os.path.exists(_FONT_PATH):
        pytest.skip("немає шрифту Arial для тестового зображення")
    path = str(tmp_path / "відомість.png")
    _draw_statement(path, angle=0.6)
    people = [make_person(pib, "Альфа") for pib in _PEOPLE + ["П'ЯТИЙ П'ятий П'ятий"]]

    result = grid.read_schedule_scan(path, people)

    assert result.reason == ""
    # "х" - те саме, що порожня клітинка: тонкий хрестик може й не дотягнути
    # до порогу чорнила, і це не помилка.
    assert _without_crosses(result.marks) == _without_crosses(_expected_marks())
    assert result.unreadable == set()
    assert sorted(result.people) == sorted(make_person(pib).key for pib in _PEOPLE)
    assert len(result.manual_rows) == 1 and "НЕВІДОМИЙ" in result.manual_rows[0].upper()
    assert "грудень" in result.text

    # Удруге - з кешу клітинок, без розпізнавання.
    calls = []
    original = grid.recognize_cell
    grid.recognize_cell = lambda image: calls.append(1) or original(image)
    try:
        again = grid.read_schedule_scan(path, people)
    finally:
        grid.recognize_cell = original
    assert again.marks == result.marks and calls == []
