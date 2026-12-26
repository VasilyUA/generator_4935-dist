"""Швидке читання лише значень клітинок книги .xlsx/.xlsm.

openpyxl.load_workbook розбирає всю книгу: стилі (шрифти, заливки, рамки),
умовне форматування, перевірку даних тощо. Реальні файли БЧС мають тисячі
шрифтів і сотні тисяч правил умовного форматування. Через це одне відкриття
тривало близько 2 с, а "Розпочати генерацію з перевіркою" читало ту саму теку чотири рази,
тобто разом близько двох хвилин. Читачам потрібні лише значення, тож тут
читається тільки:
- спільні рядки й список аркушів;
- формати чисел (лише з них видно, яка клітинка - дата);
- самі клітинки (з data_only - збережені результати формул) і межі
  об'єднаних клітинок, щоб max_row/max_column були такі самі, як в openpyxl.

ValuesWorkbook і ValuesSheet мають ту частину інтерфейсу книги openpyxl, якою
користуються читачі: sheetnames, wb[title], wb.active, ws.title, ws.max_row,
ws.max_column, ws.cell(row=, column=).value."""

import io
from xml.etree import ElementTree

from openpyxl.reader.excel import ExcelReader
from openpyxl.styles.stylesheet import Stylesheet
from openpyxl.worksheet import _reader as sheet_reader
from openpyxl.worksheet._reader import MERGE_TAG, ROW_TAG, WorkSheetParser
from openpyxl.worksheet.cell_range import CellRange
from openpyxl.worksheet.merge import MergeCells
from openpyxl.xml.constants import ARC_STYLE
from openpyxl.xml.functions import iterparse, localname

# Частини styles.xml, з яких openpyxl визначає клітинки-дати.
_NUMBER_FORMAT_PARTS = ("numFmts", "cellXfs")

# Розділи аркуша поза sheetData, які WorkSheetParser.parse розбирає, а тут
# лише звільняються з пам'яті (умовне форматування, перевірки даних тощо).
_SKIPPED_SHEET_TAGS = frozenset(getattr(sheet_reader, name) for name in (
    "COL_TAG", "PROT_TAG", "EXT_TAG", "CF_TAG", "LEGACY_TAG", "ROW_BREAK_TAG", "COL_BREAK_TAG",
    "CUSTOM_VIEWS_TAG", "PRINT_TAG", "MARGINS_TAG", "PAGE_TAG", "HEADER_TAG", "FILTER_TAG",
    "VALIDATION_TAG", "PROPERTIES_TAG", "VIEWS_TAG", "FORMAT_TAG", "SCENARIOS_TAG", "TABLE_TAG",
    "HYPERLINK_TAG"))


class _Value:
    __slots__ = ("value",)

    def __init__(self, value):
        self.value = value


class ValuesSheet:
    """Значення одного аркуша: {(рядок, колонка): значення}."""

    def __init__(self, title, values, max_row, max_column):
        self.title = title
        self._values = values
        self.max_row = max_row
        self.max_column = max_column

    def cell(self, row, column):
        return _Value(self._values.get((row, column)))


class ValuesWorkbook:
    def __init__(self, sheets, active_index):
        self._sheets = sheets
        self.sheetnames = [sheet.title for sheet in sheets]
        self._active_index = active_index

    def __getitem__(self, title):
        for sheet in self._sheets:
            if sheet.title == title:
                return sheet
        raise KeyError(f"Worksheet {title} does not exist.")

    @property
    def active(self):
        """Аркуш, вибраний у файлі (як wb.active в openpyxl), None - немає такого."""
        index = self._active_index
        return self._sheets[index] if 0 <= index < len(self._sheets) else None


class _ValuesParser(WorkSheetParser):
    """WorkSheetParser лише для рядків і об'єднаних клітинок: умовне
    форматування, перевірки даних, фільтри тощо пропускаються без розбору."""

    def parse(self):
        for _event, element in iterparse(self.source):
            tag = element.tag
            if tag == ROW_TAG:
                row = self.parse_row(element)
                element.clear()
                yield row
            elif tag == MERGE_TAG:
                self.merged_cells = MergeCells.from_tree(element)
                element.clear()
            elif tag in _SKIPPED_SHEET_TAGS:
                element.clear()


class _ValuesReader(ExcelReader):
    def read_number_formats(self):
        """Лише формати чисел зі styles.xml (без шрифтів, заливок, рамок)."""
        try:
            source = self.archive.read(ARC_STYLE)
        except KeyError:
            return
        # Нове коріння лише з потрібними частинами: видаляти з дерева lxml
        # величезний список шрифтів реального файлу - десятки секунд.
        node = ElementTree.fromstring(source)
        light = ElementTree.Element(node.tag)
        for child in node:
            if localname(child) in _NUMBER_FORMAT_PARTS:
                light.append(child)
        stylesheet = Stylesheet.from_tree(light)
        self.wb._cell_styles = stylesheet.cell_styles
        self.wb._number_formats = stylesheet.number_formats
        self.wb._date_formats = stylesheet.date_formats
        self.wb._timedelta_formats = stylesheet.timedelta_formats

    def read_sheet(self, title, part):
        # Межі - як в openpyxl: найбільші рядок і колонка серед усіх клітинок
        # файлу (і порожніх, але з форматом) та об'єднань; порожній аркуш - 1.
        values, max_row, max_column = {}, 1, 1
        with self.archive.open(part) as source:
            parser = _ValuesParser(source, self.shared_strings, data_only=self.data_only, epoch=self.wb.epoch,
                                   date_formats=self.wb._date_formats,
                                   timedelta_formats=self.wb._timedelta_formats)
            for _row, cells in parser.parse():
                for cell in cells:
                    max_row, max_column = max(max_row, cell["row"]), max(max_column, cell["column"])
                    if cell["value"] is not None:
                        values[cell["row"], cell["column"]] = cell["value"]
        for merged in (parser.merged_cells.mergeCell if parser.merged_cells else ()):
            area = CellRange(merged.ref)
            max_row, max_column = max(max_row, area.max_row), max(max_column, area.max_col)
            # В openpyxl значення об'єднання лишається лише в першій клітинці.
            inside = [(row, column) for row, column in values
                      if area.min_row <= row <= area.max_row and area.min_col <= column <= area.max_col]
            for key in inside:
                if key != (area.min_row, area.min_col):
                    del values[key]
        return ValuesSheet(title, values, max_row, max_column)

    def read_values(self):
        self.read_manifest()
        self.read_strings()
        self.read_workbook()
        self.read_number_formats()
        sheets = []
        names = []
        for sheet, rel in self.parser.find_sheets():
            names.append(sheet.name)
            if rel.target in self.valid_files and "chartsheet" not in rel.Type:
                sheets.append(self.read_sheet(sheet.name, rel.target))
        active_index = self.wb._active_sheet_index
        active_name = names[active_index] if 0 <= active_index < len(names) else None
        titles = [sheet.title for sheet in sheets]
        return ValuesWorkbook(sheets, titles.index(active_name) if active_name in titles else -1)


def load_values_workbook(path, data_only=True):
    """ValuesWorkbook файлу path. Помилки розбору - ValueError (як у
    openpyxl.load_workbook), пошкоджений архів - BadZipFile/KeyError. Файл
    читається в пам'ять одразу, тож після виклику він не лишається відкритим."""
    with open(path, "rb") as source:
        data = io.BytesIO(source.read())
    reader = _ValuesReader(data, read_only=True, data_only=data_only)
    try:
        return reader.read_values()
    except (ValueError, SyntaxError) as e:  # SyntaxError - зламаний XML (lxml чи ElementTree)
        raise ValueError(f"Unable to read workbook {path}: {e}") from e
    finally:
        reader.archive.close()
