"""content/excel_values.py: лише значення - ті самі, що дає повний openpyxl
(вигадані дані)."""

import zipfile
from datetime import date, datetime

import pytest
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill

from content.excel_values import load_values_workbook


def _book(path):
    wb = Workbook()
    tabel = wb.active
    tabel.title = "ТАБЕЛЬ"
    tabel["A1"] = "ПІБ"
    tabel["B1"] = datetime(2026, 12, 1)
    tabel["B1"].number_format = "DD.MM.YYYY"
    tabel["C1"] = date(2026, 12, 2)
    tabel["C1"].number_format = "dd mmm"  # власний формат дати
    tabel["A2"] = "ПЕРШИЙ Перший Перший"
    tabel["B2"] = 70
    tabel["C2"] = " ВП "
    tabel["D2"] = 1.5
    tabel["D2"].number_format = "0.00"
    tabel["B3"] = "=B2*2"  # формула без збереженого результату
    tabel["F9"].fill = PatternFill("solid", fgColor="FFFF00")  # лише стиль - межі аркуша ширші
    tabel["A12"] = "Підпис"
    tabel["A12"].font = Font(bold=True)
    tabel.merge_cells("A12:H14")
    bchs = wb.create_sheet("БЧС")
    bchs["A1"] = "Альфа 15.12.2026"
    wb.create_sheet("Порожній")
    wb.active = 1
    wb.save(path)


def test_values_match_full_openpyxl(tmp_path):
    path = str(tmp_path / "Альфа.xlsx")
    _book(path)

    full = load_workbook(path, data_only=True)
    values = load_values_workbook(path)

    assert values.sheetnames == full.sheetnames
    assert values.active.title == full.active.title == "БЧС"
    for title in full.sheetnames:
        expected, actual = full[title], values[title]
        assert (actual.max_row, actual.max_column) == (expected.max_row, expected.max_column)
        for row in range(1, expected.max_row + 2):
            for column in range(1, expected.max_column + 2):
                assert actual.cell(row=row, column=column).value == expected.cell(row=row, column=column).value
    tabel = values["ТАБЕЛЬ"]
    assert (tabel.max_row, tabel.max_column) == (14, 8)  # об'єднання A12:H14
    assert tabel.cell(row=1, column=2).value == datetime(2026, 12, 1)
    assert tabel.cell(row=1, column=3).value == datetime(2026, 12, 2)
    assert tabel.cell(row=2, column=3).value == " ВП "


def test_unknown_sheet_raises_key_error(tmp_path):
    path = str(tmp_path / "Альфа.xlsx")
    _book(path)

    with pytest.raises(KeyError):
        load_values_workbook(path)["Немає"]


def test_broken_sheet_xml_is_a_value_error(tmp_path):
    good, broken = str(tmp_path / "Альфа.xlsx"), str(tmp_path / "Браво.xlsx")
    _book(good)
    with zipfile.ZipFile(good) as source, zipfile.ZipFile(broken, "w") as target:
        for item in source.infolist():
            data = source.read(item.filename)
            if item.filename == "xl/worksheets/sheet1.xml":
                data = data[: len(data) // 2]  # обірваний XML
            target.writestr(item, data)

    with pytest.raises(ValueError):
        load_values_workbook(broken)
