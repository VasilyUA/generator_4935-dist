"""Аркуші ручної перевірки mis_match.xlsx (content/review_sheet.py; прохання
користувача 29.12.2026: не окремими .txt, а аркушами) - на вигаданих записах."""

import os
from datetime import date, datetime

from openpyxl import load_workbook

from content.ignore_marks import REVIEW_TABLE, REVIEWED, Mark, read_marks
from content.mismatch_workbook import PAYMENTS_REVIEW_SHEET_TITLE, REVIEW_SHEET_TITLE
from content.review_sheet import not_listed, write_review_sheet
from content.status_names import to_display

_FIRST = "ПЕРШИЙ Перший Перший"
_SECOND = "ДРУГИЙ Другий Другий"
_ITEMS = [
    {"reason": "Дві дати в рядку.", "pib_raw": _FIRST, "report_date": date(2026, 12, 2), "raw_text": "текст 1"},
    {"reason": "Невідомий заголовок.", "pib_raw": _SECOND, "report_date": date(2026, 12, 2), "status": "ШП"},
    {"reason": "Рядок без людини.", "pib_raw": None, "report_date": date(2026, 12, 1), "raw_text": "щось"},
]


def _table(path):
    """(аркуш ручної перевірки, номер рядка шапки)."""
    ws = load_workbook(path)[REVIEW_SHEET_TITLE]
    header = next(row for row in range(1, ws.max_row + 1) if ws.cell(row=row, column=1).value == "Дата")
    return ws, header


def test_records_are_rows_with_a_choice_for_a_person_and_a_date(tmp_path):
    path = str(tmp_path / "mis_match.xlsx")

    assert write_review_sheet(REVIEW_SHEET_TITLE, _ITEMS, path) == path

    ws, header = _table(path)
    rows = [[ws.cell(row=row, column=column).value or None for column in range(1, 7)]
            for row in range(header, header + 4)]
    assert rows == [
        ["Дата", "ПІБ", "Ігнорувати", "Що перевірити", "Статус", "Текст рапорту"],
        [datetime(2026, 12, 1), None, None, "Рядок без людини.", None, "щось"],
        [datetime(2026, 12, 2), _SECOND, None, "Невідомий заголовок.", to_display("ШП"), None],
        [datetime(2026, 12, 2), _FIRST, None, "Дві дати в рядку.", None, "текст 1"],
    ]
    [validation] = ws.data_validations.dataValidation
    assert [f"C{header + offset}" in validation for offset in (1, 2, 3)] == [False, True, True]


def test_checked_record_is_read_back(tmp_path):
    path = str(tmp_path / "mis_match.xlsx")
    write_review_sheet(REVIEW_SHEET_TITLE, _ITEMS, path)
    wb = load_workbook(path)
    wb[REVIEW_SHEET_TITLE].cell(row=_table(path)[1] + 3, column=3).value = REVIEWED
    wb.save(path)

    assert read_marks(path) == [Mark(REVIEW_TABLE, "", _FIRST, date(2026, 12, 2), date(2026, 12, 2))]


def test_no_records_remove_the_sheet(tmp_path):
    path = str(tmp_path / "mis_match.xlsx")
    write_review_sheet(REVIEW_SHEET_TITLE, _ITEMS, path)

    assert write_review_sheet(REVIEW_SHEET_TITLE, [], path) is None
    assert not os.path.exists(path)


def test_records_of_one_sheet_are_not_repeated_on_the_other(tmp_path):
    """Те, що вже є на аркуші "Ручна перевірка", на аркуш виплат не
    переноситься."""
    path = str(tmp_path / "mis_match.xlsx")
    write_review_sheet(REVIEW_SHEET_TITLE, _ITEMS, path)
    new = {"reason": "Виплата без підстави.", "pib_raw": _FIRST, "report_date": date(2026, 12, 2)}

    assert not_listed([*_ITEMS, new], path, REVIEW_SHEET_TITLE) == [new]
    assert not_listed(_ITEMS, path, PAYMENTS_REVIEW_SHEET_TITLE) == _ITEMS
    assert not_listed(_ITEMS, str(tmp_path / "немає.xlsx"), REVIEW_SHEET_TITLE) == _ITEMS
