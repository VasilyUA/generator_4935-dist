"""utils/xlsx_patch.py - точкові зміни книги .xlsx у її XML: вставка колонки
(зсув формул, умовного форматування, перевірки даних, фільтра, закріплення,
ширин, імен книги), запис тексту, збереження без зачіпання решти архіву.
Синтетичні книги; ПІБ - вигадані."""
import os
import sys
import zipfile
from datetime import datetime
from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

sys.path.append(str(Path(__file__).resolve().parent.parent))

from utils.xlsx_patch import XlsxBook, XlsxPatchError, shift_formula, shift_reference, shift_sqref

DAYS = [datetime(2026, 11, 1), datetime(2026, 11, 2)]


def _book(path, chart=False):
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Табель"
    sheet.append(["ПІДРОЗДІЛ", "ПОСАДА", "ЗВАННЯ", "ПІБ", *DAYS, "ПІДСТАВИ", "ЛІЧБА"])
    sheet.append(["Підрозділ 1", "Стрілець", "солдат", "ПЕРШИЙ Перший Першович", 100, 30, None, "=COUNTIF(E2:F2,100)"])
    sheet.append(["Підрозділ 1", "Стрілець", "солдат", "ДРУГИЙ Другий Другович", 30, 100, "наказ", "=COUNTIF(E3:F3,100)"])
    sheet["D1"].font = Font(bold=True)
    sheet["D2"].fill = PatternFill("solid", start_color="FFFF00")
    sheet.conditional_formatting.add("D2:D3", FormulaRule(formula=["$H2>0"], fill=PatternFill("solid", start_color="FF0000")))
    sheet.conditional_formatting.add("E2:F3", CellIsRule(operator="equal", formula=["100"], font=Font(bold=True)))
    validation = DataValidation(type="list", formula1="$E$2:$E$3")
    validation.add("G2:G3")
    sheet.add_data_validation(validation)
    sheet.merge_cells("G5:H5")
    sheet.freeze_panes = "G2"  # закріплено A:F - і ПІБ, і дні, як у реальному ОБЛІК
    sheet.auto_filter.ref = "A1:H3"
    sheet.column_dimensions["D"].width = 31
    sheet.column_dimensions["G"].width = 20
    sheet.print_area = "A1:H3"
    other = workbook.create_sheet("Інший")
    other["A1"] = "='Табель'!H2"
    other["A2"] = "=SUM(Табель!E2:F3)"
    other["A3"] = "=B1"
    other["A4"] = '="E2"&Табель!D2'
    workbook.defined_names["Люди"] = DefinedName("Люди", attr_text="Табель!$D$2:$D$3")
    workbook.defined_names["Дні"] = DefinedName("Дні", attr_text="Табель!$E$1:$F$1")
    if chart:
        bars = BarChart()
        bars.add_data(Reference(sheet, min_col=5, min_row=1, max_row=3), titles_from_data=True)
        sheet.add_chart(bars, "J2")
    workbook.save(path)
    with zipfile.ZipFile(path, "a") as archive:
        archive.writestr("customXml/item1.xml", b"<?xml version='1.0'?><extra>\xd0\xb1\xd0\xb0\xd0\xb9\xd1\x82\xd0\xb8</extra>")
    return path


def _parts(path):
    with zipfile.ZipFile(path) as archive:
        return {info.filename: archive.read(info.filename) for info in archive.infolist()}


# ---------------------------------------------------------------- посилання


@pytest.mark.parametrize("reference, expected", [
    ("D2", "D2"), ("E2", "F2"), ("$E$2", "$F$2"), ("A1:H3", "A1:I3"), ("$E$2:$F$3", "$F$2:$G$3"),
    ("D:D", "D:D"), ("E:F", "F:G"), ("$1:$1", "$1:$1"), ("Люди", None), ("#REF!", None), ("A1:B2:C3", None),
])
def test_shift_reference(reference, expected):
    assert shift_reference(reference, 5) == expected


def test_shift_sqref_keeps_parts_left_of_the_column():
    assert shift_sqref("D2:D392 D394:D1048576 E1", 5) == "D2:D392 D394:D1048576 F1"


@pytest.mark.parametrize("formula, formula_sheet, expected", [
    ("COUNTIF(E2:F2,100)", "Табель", "COUNTIF(F2:G2,100)"),
    ("COUNTIF(E2:F2,100)", "Інший", "COUNTIF(E2:F2,100)"),
    ("'Табель'!H2+Інший!H2", "Інший", "'Табель'!I2+Інший!H2"),
    ('"E2"&Табель!E2', "Інший", '"E2"&Табель!F2'),
    ("[1]Табель!E2+Люди", "Табель", "[1]Табель!E2+Люди"),
    ("SUM(Табель!E:E)", None, "SUM(Табель!F:F)"),
    ("Табель!$1:$1", None, "Табель!$1:$1"),
    ("ТАБЕЛЬ!E2", None, "ТАБЕЛЬ!F2"),
])
def test_shift_formula(formula, formula_sheet, expected):
    assert shift_formula(formula, 5, "Табель", formula_sheet) == expected


# ---------------------------------------------------------------- вставка колонки


def test_insert_column_shifts_everything_that_points_right_of_it(tmp_path):
    path = _book(tmp_path / "ОБЛІК.xlsx")
    before = _parts(path)
    book = XlsxBook(path)

    book.sheet("Табель").insert_column(5)
    book.save()

    workbook = load_workbook(path)
    sheet = workbook["Табель"]
    assert [sheet.cell(1, column).value for column in range(4, 10)] == ["ПІБ", None, *DAYS, "ПІДСТАВИ", "ЛІЧБА"]
    assert sheet["I2"].value == "=COUNTIF(F2:G2,100)"
    assert sheet["I3"].value == "=COUNTIF(F3:G3,100)"
    rules = {str(item.sqref): [rule.formula for rule in item.rules] for item in sheet.conditional_formatting}
    assert rules == {"D2:D3": [["$I2>0"]], "F2:G3": [["100"]]}
    validation = sheet.data_validations.dataValidation[0]
    assert (str(validation.sqref), validation.formula1) == ("H2:H3", "$F$2:$F$3")
    assert [str(cells) for cells in sheet.merged_cells.ranges] == ["H5:I5"]
    assert sheet.freeze_panes == "H2"
    assert sheet.auto_filter.ref == "A1:I3"
    assert sheet.column_dimensions["D"].width == 31
    assert sheet.column_dimensions["H"].width == 20
    assert sheet.print_area == "'Табель'!$A$1:$I$3"
    assert sheet["D2"].fill.start_color.rgb.endswith("FFFF00")
    other = workbook["Інший"]
    assert [other[f"A{row}"].value for row in range(1, 5)] == [
        "='Табель'!I2", "=SUM(Табель!F2:G3)", "=B1", '="E2"&Табель!D2']
    assert workbook.defined_names["Люди"].attr_text == "Табель!$D$2:$D$3"
    assert workbook.defined_names["Дні"].attr_text == "Табель!$F$1:$G$1"
    after = _parts(path)
    assert after["customXml/item1.xml"] == before["customXml/item1.xml"]
    assert list(after) == list(before)


def test_frozen_area_grows_only_when_the_column_is_inside_it(tmp_path):
    path = _book(tmp_path / "ОБЛІК.xlsx")
    book = XlsxBook(path)

    book.sheet("Табель").insert_column(7)  # одразу за закріпленою областю
    book.save()

    assert load_workbook(path)["Табель"].freeze_panes == "G2"


def test_insert_is_refused_before_any_change_when_the_sheet_has_a_chart(tmp_path):
    path = _book(tmp_path / "ОБЛІК.xlsx", chart=True)
    book = XlsxBook(path)

    with pytest.raises(XlsxPatchError, match="drawing"):
        book.sheet("Табель").insert_column(5)

    assert not book.changed


def test_calc_chain_is_dropped_after_insert(tmp_path):
    path = _book(tmp_path / "ОБЛІК.xlsx")
    parts = _parts(path)
    parts["xl/calcChain.xml"] = (b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                                 b'<calcChain xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
                                 b'<c r="H2" i="1"/></calcChain>')
    parts["xl/_rels/workbook.xml.rels"] = parts["xl/_rels/workbook.xml.rels"].replace(
        b"</Relationships>", b'<Relationship Id="rId99" Type="http://schemas.openxmlformats.org/officeDocument/2006/'
                             b'relationships/calcChain" Target="calcChain.xml"/></Relationships>')
    parts["[Content_Types].xml"] = parts["[Content_Types].xml"].replace(
        b"</Types>", b'<Override PartName="/xl/calcChain.xml" ContentType="application/vnd.openxmlformats-officedocument.'
                     b'spreadsheetml.calcChain+xml"/></Types>')
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as archive:
        for name, data in parts.items():
            archive.writestr(name, data)
    book = XlsxBook(path)

    book.sheet("Табель").insert_column(5)
    book.save()

    after = _parts(path)
    assert "xl/calcChain.xml" not in after
    assert b"calcChain" not in after["xl/_rels/workbook.xml.rels"]
    assert b"calcChain" not in after["[Content_Types].xml"]
    assert load_workbook(path)["Табель"]["I2"].value == "=COUNTIF(F2:G2,100)"


# ---------------------------------------------------------------- клітинки


def test_set_text_creates_cells_in_order_and_reads_back(tmp_path):
    path = _book(tmp_path / "ОБЛІК.xlsx")
    book = XlsxBook(path)
    sheet = book.sheet("Табель")

    sheet.set_text(2, 7, "  оборона ВОП ")
    sheet.set_text(3, 7, "")
    sheet.set_text(9, 2, "новий рядок")
    sheet.set_text(9, 1, "перший")
    book.save()

    reopened = XlsxBook(path).sheet("Табель")
    assert reopened.text(2, 7) == "  оборона ВОП "
    assert reopened.text(3, 7) is None
    assert reopened.row_texts(9) == {1: "перший", 2: "новий рядок"}
    assert reopened.text(1, 4) == "ПІБ"
    loaded = load_workbook(path)["Табель"]
    assert (loaded["G2"].value, loaded["A9"].value, loaded["B9"].value) == ("  оборона ВОП ", "перший", "новий рядок")


def test_formula_is_never_overwritten(tmp_path):
    path = _book(tmp_path / "ОБЛІК.xlsx")
    sheet = XlsxBook(path).sheet("Табель")

    assert sheet.has_formula(2, 8)
    with pytest.raises(XlsxPatchError, match="формула"):
        sheet.set_text(2, 8, "текст")


def test_new_column_at_the_end_joins_dimension_and_filter(tmp_path):
    path = _book(tmp_path / "ОБЛІК.xlsx")
    book = XlsxBook(path)
    sheet = book.sheet("Табель")
    column = sheet.last_used_column() + 1

    sheet.include_column(column)
    sheet.set_column_width(column, 14)
    sheet.set_text(1, column, "Генерувати БР", style=sheet.style(1, 4))
    sheet.copy_column_styles(4, column)
    book.save()

    loaded = load_workbook(path)["Табель"]
    assert column == 9
    assert loaded.auto_filter.ref == "A1:I3"
    assert loaded.dimensions.endswith(":I5")
    assert loaded.column_dimensions["I"].width == 14
    assert loaded["I1"].font.bold
    assert loaded["I2"].fill.start_color.rgb.endswith("FFFF00")


def test_unchanged_book_is_not_rewritten(tmp_path):
    path = _book(tmp_path / "ОБЛІК.xlsx")
    stamp = os.path.getmtime(path)
    before = _parts(path)

    XlsxBook(path).save()

    assert os.path.getmtime(path) == stamp
    assert _parts(path) == before


@pytest.mark.skipif(sys.platform != "win32", reason="блокування відкритого файлу - поведінка Windows")
def test_book_open_elsewhere_stays_intact(tmp_path):
    path = _book(tmp_path / "ОБЛІК.xlsx")
    before = _parts(path)
    book = XlsxBook(path)
    book.sheet("Табель").set_text(2, 7, "змінено")

    with open(path, "rb"):
        with pytest.raises(PermissionError):
            book.save()

    assert _parts(path) == before
    assert [name for name in os.listdir(tmp_path) if name != "ОБЛІК.xlsx"] == []


def test_not_an_xlsx_is_refused(tmp_path):
    path = tmp_path / "ОБЛІК.xls"
    path.write_bytes(b"\xd0\xcf\x11\xe0 old excel")

    with pytest.raises(XlsxPatchError):
        XlsxBook(path)
