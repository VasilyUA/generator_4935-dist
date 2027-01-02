"""Аркуш "Розрахунок" ОБЛІК для виплат: сума на позначених людей за днями зі
100 (прохання користувача 29.12.2026)."""

import zipfile
from datetime import datetime

import pytest
from openpyxl import Workbook, load_workbook

import constants
from content.calculation_sheet import HEADER_ROW, HEADERS, SHEET_TITLE, add_calculation_sheet, enable_checkboxes
from content.oblik_timesheet import Timesheet


def _timesheet(tmp_path):
    wb = Workbook()
    ws = wb.worksheets[0]
    ws.title = "Табель"
    ws.append(["ПОСАДА", "ПІБ", datetime(2026, 10, 31), datetime(2026, 11, 1)])
    ws.append(["Посада1", "ПЕРШИЙ Перший Перший", 100, 100])
    ws.append(["Посада2", "ДРУГИЙ Другий Другий", 30, 100])
    path = tmp_path / "ОБЛІК.xlsx"
    wb.save(path)
    return Timesheet(str(path), "Табель")


def test_people_from_the_settings_are_ticked_on_top_with_the_sum(tmp_path):
    """Щоб не позначати щоразу (прохання користувача 29.12.2026): люди зі
    списку налаштувань стоять угорі вже позначені, сума вписана, а ПІБ, якого
    в табелі немає, повертається - щоб про нього сказати."""
    timesheet = _timesheet(tmp_path)

    unknown = add_calculation_sheet(timesheet, 50000.0, ("другий другий  другий", "НЕМАЄ Такої Людини"))

    sheet = timesheet.wb[SHEET_TITLE]
    assert [[cell.value for cell in sheet[row][:3]] for row in (HEADER_ROW + 1, HEADER_ROW + 2)] == [
        [True, "Другий", "ДРУГИЙ Другий Другий"], [False, "Перший", "ПЕРШИЙ Перший Перший"]]
    assert sheet["C2"].value == 50000.0
    assert unknown == ["НЕМАЄ Такої Людини"]


def test_the_sum_typed_in_the_settings_becomes_a_number(monkeypatch):
    monkeypatch.delitem(constants._DATA, "CALCULATION_SUM", raising=False)
    assert constants._calculation_sum() is None
    monkeypatch.setitem(constants._DATA, "CALCULATION_SUM", "50 000,50")
    assert constants._calculation_sum() == 50000.5
    monkeypatch.setitem(constants._DATA, "CALCULATION_SUM", "п'ятсот")
    with pytest.raises(ValueError, match="НАЛАШТУВАННЯ.*Сума розрахунку.*числом"):
        constants._calculation_sum()


def test_every_person_gets_a_checkbox_and_formulas_for_the_share(tmp_path):
    timesheet = _timesheet(tmp_path)
    add_calculation_sheet(timesheet)
    add_calculation_sheet(timesheet)  # ще раз - аркуш будується заново, не другий
    path = str(tmp_path / "готовий.xlsx")
    timesheet.save(path)
    enable_checkboxes(path)
    enable_checkboxes(path)  # двічі нічого не дописує

    book = load_workbook(path)
    assert book.sheetnames == ["Табель", SHEET_TITLE]
    sheet = book[SHEET_TITLE]
    assert [cell.value for cell in sheet[HEADER_ROW]] == list(HEADERS)
    first = [cell.value for cell in sheet[HEADER_ROW + 1]]
    assert first[:3] == [False, "Перший", "ПЕРШИЙ Перший Перший"]
    formula = str(first[5])
    assert "COUNTIFS" in formula and "'Табель'!$C$2:$D$3" in formula
    assert sheet["C3"].value == datetime(2026, 10, 31) and sheet["C4"].value == datetime(2026, 11, 1)
    with zipfile.ZipFile(path) as archive:
        assert "xl/featurePropertyBag/featurePropertyBag.xml" in archive.namelist()
        assert archive.read("xl/styles.xml").decode().count("xfComplement i=") == 1
        assert archive.read("[Content_Types].xml").decode().count("featurepropertybag") == 1
