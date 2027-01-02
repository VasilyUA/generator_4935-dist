"""Колонка "Ігнорувати" аркушів mis_match.xlsx (content/ignore_marks.py) і запис
обраного в книгу налаштувань (utils/project_settings.add_ignore_marks) -
прохання користувача 29.12.2026; вигадані ПІБ."""

from datetime import date, datetime, timedelta

import pytest
from openpyxl import Workbook, load_workbook
from test_timesheet_settings import _data, _write

from content import ignore_marks
from content.ignore_marks import DAYS, IGNORE_TABLE, MONTH, REVIEW_TABLE, REVIEWED, Mark, Problem, SheetCount
from utils import project_settings as ps

_FIRST = "ПЕРШИЙ Перший Перший"
_SECOND = "ДРУГИЙ Другий Другий"
_THIRD = "ТРЕТІЙ Третій Третій"


def _day(number):
    return date(2026, 12, number)


def _report(tmp_path, answers=None):
    """Аркуш зі списками "Ігнорувати" (другий - на два рядки, третій - ручної
    перевірки), рядком людини без списку й текстом під таблицею; answers - що
    обрано в клітинках."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Розбіжності БЧС"
    ignore_marks.add_choice(ws, 2, 2, name=_FIRST, check="BCHS", days=[_day(2), _day(1), _day(5)])
    ignore_marks.add_choice(ws, 3, 2, name=_SECOND, check="BCHS", days=[_day(3)], rows=2)
    ignore_marks.add_choice(ws, 5, 2, name=_THIRD, check="", days=[_day(4), _day(5)], table=REVIEW_TABLE)
    ignore_marks.note_person(ws, 6, _FIRST.lower())
    ignore_marks.note_message(ws, 8, 2)
    for cell, answer in (answers or {}).items():
        ws[cell] = answer
    path = tmp_path / "mis_match.xlsx"
    wb.save(path)
    return str(path)


def test_chosen_answers_become_periods(tmp_path):
    """"ці дні" - проміжками дат, "до кінця місяця" - від першого дня, "так"
    ручної перевірки - кожен день окремо."""
    path = _report(tmp_path, {"B2": DAYS, "B3": MONTH, "B5": REVIEWED})

    assert ignore_marks.read_marks(path) == [
        Mark(IGNORE_TABLE, "BCHS", _FIRST, _day(1), _day(2)),
        Mark(IGNORE_TABLE, "BCHS", _FIRST, _day(5), _day(5)),
        Mark(IGNORE_TABLE, "BCHS", _SECOND, _day(3), _day(31)),
        Mark(REVIEW_TABLE, "", _THIRD, _day(4), _day(4)),
        Mark(REVIEW_TABLE, "", _THIRD, _day(5), _day(5)),
    ]
    # У списку рядка - і кожна його дата; "так" ручної перевірки - без дат.
    validations = load_workbook(path)["Розбіжності БЧС"].data_validations.dataValidation
    assert [(str(validation.sqref), validation.formula1) for validation in validations] == [
        ("B2", f'"{DAYS},{MONTH},01.12,02.12,05.12"'), ("B3", f'"{DAYS},{MONTH},03.12"'), ("B5", f'"{REVIEWED}"')]


@pytest.mark.parametrize("answers, unknown", [
    ({}, []),
    ({"B2": "інше", "B5": DAYS}, [Problem("Розбіжності БЧС", _FIRST, "інше"),
                                  Problem("Розбіжності БЧС", _THIRD, DAYS)]),
], ids=["nothing", "not-from-the-list"])
def test_what_is_not_taken_is_reported(tmp_path, answers, unknown):
    problems = []
    assert ignore_marks.read_marks(_report(tmp_path, answers), problems) == []
    assert problems == unknown


@pytest.mark.parametrize("typed, periods", [
    ("2.12", [(2, 2)]),
    ("02.12.2026", [(2, 2)]),
    ("2", [(2, 2)]),
    ("2,12", [(2, 2)]),  # кома цифрового блоку
    (" 1.12 - 2.12 ", [(1, 2)]),
    ("1–2.12", [(1, 2)]),
    ("1.12-5.12", [(1, 5)]),  # вписаний проміжок - увесь, разом із днями, що б'ються
    ("5.12, 1.12; 2", [(1, 2), (5, 5)]),
    (datetime(2026, 12, 2), [(2, 2)]),
    (2, [(2, 2)]),
])
def test_typed_days_are_taken_instead_of_a_choice(tmp_path, typed, periods):
    """Прохання користувача 29.12.2026: "якщо необхідно вибрати, які саме дні,
    напр. один". Рядок тут - 01.12, 02.12 і 05.12."""
    problems = []

    marks = ignore_marks.read_marks(_report(tmp_path, {"B2": typed}), problems)

    assert marks == [Mark(IGNORE_TABLE, "BCHS", _FIRST, _day(start), _day(end)) for start, end in periods]
    assert problems == []


@pytest.mark.parametrize("typed, periods, unknown", [
    ("3.12", [], "3.12"),  # такого дня в рядку немає
    ("2.12, 7", [(2, 2)], "7"),
    ("31.11", [], "31.11"),
    ("5.12-1.12", [], "5.12-1.12"),  # навпаки: вийшов би майже рік
    ("завтра", [], "завтра"),
])
def test_typed_days_outside_the_row_are_not_taken(tmp_path, typed, periods, unknown):
    problems = []

    marks = ignore_marks.read_marks(_report(tmp_path, {"B2": typed}), problems)

    assert marks == [Mark(IGNORE_TABLE, "BCHS", _FIRST, _day(start), _day(end)) for start, end in periods]
    assert problems == [Problem("Розбіжності БЧС", _FIRST, unknown)]


@pytest.mark.parametrize("typed, first, last", [
    ("31.12-1.01", date(2026, 12, 31), date(2027, 1, 1)),
    ("31-1", date(2026, 12, 31), date(2027, 1, 1)),
    ("31", date(2026, 12, 31), date(2026, 12, 31)),
    ("1.01", date(2027, 1, 1), date(2027, 1, 1)),
])
def test_typed_days_across_the_new_year(tmp_path, typed, first, last):
    wb = Workbook()
    ignore_marks.add_choice(wb.active, 2, 2, name=_FIRST, check="BCHS", days=[date(2026, 12, 31), date(2027, 1, 1)])
    wb.active["B2"] = typed
    path = str(tmp_path / "mis_match.xlsx")
    wb.save(path)

    assert ignore_marks.read_marks(path) == [Mark(IGNORE_TABLE, "BCHS", _FIRST, first, last)]


@pytest.mark.parametrize("count, offered", [(32, 32), (90, 38)], ids=["month", "too-long"])
def test_the_list_of_dates_fits_excel(count, offered):
    """Випадний список Excel - до 255 знаків, довший псує файл: місяць ОБЛІК
    влазить увесь, з довшого проміжку лишаються найпізніші дати."""
    days = [date(2026, 10, 1) + timedelta(days=offset) for offset in range(count)]
    ws = Workbook().active

    ignore_marks.add_choice(ws, 2, 2, name=_FIRST, check="BCHS", days=days)

    (validation,) = ws.data_validations.dataValidation
    assert len(validation.formula1.strip('"')) <= 255
    assert validation.formula1.strip('"').split(",") == [DAYS, MONTH] + [f"{day:%d.%m}" for day in days[-offered:]]


def test_day_cells_are_text_with_a_hint_and_accept_typing(tmp_path):
    """Без текстового формату Excel перетворив би вписане "28.12" на дату чи
    число; "так" ручної перевірки - лише зі списку."""
    ws = load_workbook(_report(tmp_path))["Розбіжності БЧС"]
    validations = {str(validation.sqref): validation for validation in ws.data_validations.dataValidation}
    days, review = validations["B2"], validations["B5"]

    assert not days.showErrorMessage and days.showInputMessage and days.prompt == ignore_marks.PROMPT
    assert review.showErrorMessage and not review.showInputMessage
    assert len(ignore_marks.PROMPT) <= 255  # більше Excel не приймає
    assert [ws[cell].number_format for cell in ("B2", "B3", "B5")] == ["@", "@", "General"]


def test_missing_or_broken_report(tmp_path):
    assert ignore_marks.read_marks(str(tmp_path / "немає.xlsx")) == []
    assert ignore_marks.sheet_counts(str(tmp_path / "немає.xlsx")) == []
    broken = tmp_path / "mis_match.xlsx"
    broken.write_bytes(b"not a workbook")
    assert ignore_marks.read_marks(str(broken)) is None


def test_sheet_counts_people_once_and_the_message(tmp_path):
    assert ignore_marks.sheet_counts(_report(tmp_path)) == [SheetCount("Розбіжності БЧС", 3, 4, 2)]


# --- запис у НАЛАШТУВАННЯ.xlsx ----------------------------------------------


def _others(data):
    return {key: value for key, value in data.items() if key != "IGNORE_LISTS"}


def test_marks_go_into_the_ignore_and_review_tables(tmp_path):
    path = str(_write(tmp_path))
    marks = [
        Mark(IGNORE_TABLE, "BCHS", _FIRST, _day(1), _day(2)),
        Mark(IGNORE_TABLE, "BCHS", _FIRST, _day(3), _day(3)),  # межує - одним періодом
        Mark(IGNORE_TABLE, "UNIT_REPORTS", _SECOND, date(2026, 12, 17), date(2026, 12, 17)),  # уже вписано
        Mark(REVIEW_TABLE, "", _SECOND, _day(6), _day(6)),
    ]

    assert ps.add_ignore_marks(path, marks) == [f"{_FIRST} - Розбіжності БЧС, 01.12.2026-03.12.2026",
                                                f"{_SECOND} - без ручної перевірки за 06.12.2026"]

    after = ps.read_settings(path)
    assert after["IGNORE_LISTS"]["BCHS"] == [{"period": "01.12.2026-03.12.2026", "name": _FIRST}]
    assert after["IGNORE_LISTS"]["UNIT_REPORTS"] == _data()["IGNORE_LISTS"]["UNIT_REPORTS"]
    for key in ("EXCLUDE_FROM_REVIEW", "EXCLUDE_FROM_PAYMENTS_REVIEW"):
        assert {"date": "06.12.2026", "name": _SECOND} in after[key]
    assert ps.add_ignore_marks(path, marks) == []  # удруге нічого не додається


def test_full_table_gets_new_rows_without_touching_other_settings(tmp_path):
    path = str(_write(tmp_path))
    before = ps.read_settings(path)
    people = [f"ЛЮДИНА{number:02d} Людина Людина" for number in range(60)]

    added = ps.add_ignore_marks(path, [Mark(IGNORE_TABLE, "BCHS", name, _day(1), _day(1)) for name in people])

    after = ps.read_settings(path)
    assert len(added) == 60
    assert after["IGNORE_LISTS"]["BCHS"] == [{"period": "01.12.2026", "name": name} for name in people]
    assert {**after["IGNORE_LISTS"], "BCHS": []} == before["IGNORE_LISTS"]
    assert _others(after) == _others(before)
