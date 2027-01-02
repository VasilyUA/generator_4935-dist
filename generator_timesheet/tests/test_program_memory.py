"""Пам'ять програми - аркуш книги налаштувань (content/program_memory.py;
прохання користувача 28.12.2026: без окремих файлів json)."""

from openpyxl import load_workbook
from test_timesheet_settings import _data

from content.program_memory import MEMORY_SHEET, load_memory, save_memory
from utils import project_settings
from utils import settings_book as sb

_TICKS = {"fetch_bchs": "Отримати з Signal: файли БЧС"}


def test_memory_lives_in_the_settings_book_without_changing_its_settings(tmp_path):
    path = str(tmp_path / "НАЛАШТУВАННЯ.xlsx")
    project_settings.write_settings(path, _data())
    before = project_settings.load_settings(path)

    assert save_memory(path, _TICKS)
    assert save_memory(path, _TICKS)  # аркуш не множиться

    assert load_memory(path) == (_TICKS, False)
    assert project_settings.load_settings(path) == before
    sheetnames = load_workbook(path).sheetnames
    assert sheetnames.count(MEMORY_SHEET) == 1 and sheetnames[-1] == MEMORY_SHEET
    ws = load_workbook(path)[MEMORY_SHEET]
    assert ws.column_dimensions["H"].hidden and ws.column_dimensions["I"].hidden


def test_rows_of_the_removed_decisions_are_noticed_and_dropped(tmp_path):
    """Рядки колишнього аркуша "Що вирішити" (29.12.2026 його прибрано)
    зникають при наступному записі."""
    path = str(tmp_path / "НАЛАШТУВАННЯ.xlsx")
    project_settings.write_settings(path, _data())
    assert save_memory(path, _TICKS)
    wb = sb.load_editable(path)
    ws = wb[MEMORY_SHEET]
    row = ws.max_row + 1
    ws.cell(row=row, column=1, value="Відкласти")
    ws.cell(row=row, column=8, value="рішення")
    ws.cell(row=row, column=9, value="ключ")
    wb.save(path)

    assert load_memory(path) == (_TICKS, True)
    assert save_memory(path, _TICKS) and load_memory(path) == (_TICKS, False)


def test_without_the_book_there_is_no_memory(tmp_path):
    path = str(tmp_path / "немає.xlsx")

    assert load_memory(path) == ({}, False) and save_memory(path, _TICKS) is False
