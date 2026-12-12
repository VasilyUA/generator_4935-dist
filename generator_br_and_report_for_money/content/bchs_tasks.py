"""Завдання людини з файлів БЧС підрозділів - для колонки завдань ОБЛІК.xlsx і
для БР "вхід вихід" ("... із завданням {task}"): колонка "Бойове завдання яке виконує
військовослужбовець" (група "ПО ДОКУМЕНТАХ НА ВИПЛАТИ") аркуша "БЧС".

Власна копія логіки читання generator_timesheet (content/information_unit_reader.py:
пошук колонок за заголовком, .xls через xlrd, обхід пошкоджених стилів) - проєкти
не імпортують один одного (рішення користувача).

Файли лежать у resources/information_unit: тека на кожен завантажений день
("дд.мм.рррр", її заповнює sync/signal_bchs.py з Signal) і файли поза Signal у
самій теці information_unit (напр. управління й штаб - "Файл БЧС поза Signal"
аркуша "Загальні"). Колонка завдань ОБЛІК.xlsx (content/oblik_columns.py) -
найпізніший завантажений день, де людина є; БР "вхід вихід" - день входу
(BchsDayTasks)."""
import glob
import os
import re
import warnings
from datetime import datetime
from zipfile import BadZipFile

import xlrd
from openpyxl import load_workbook
from openpyxl.drawing.text import Font as _DrawingFont
from openpyxl.styles.fonts import Font as _StyleFont
from xlrd import xldate

from content.entry_exit import pib_key
from utils.xlsx_patch import XlsxBook

# Деякі реальні файли БЧС мають малюнок зі стилем, де "panose" порожній, чи
# шрифт з family > 14 - openpyxl тоді не відкриває файл узагалі, хоча Excel
# відкриває. Межі послаблено так само, як у generator_timesheet.
_DrawingFont.panose.pattern = "[0-9a-fA-F]*$"
_DrawingFont.panose.test_pattern = re.compile(_DrawingFont.panose.pattern, re.VERBOSE)
_StyleFont.family.max = 255  # pyright: ignore[reportAttributeAccessIssue]

SUPPORTED_EXTENSIONS = (".xlsx", ".xlsm", ".xls")
_XLS_EXTENSION = ".xls"
_XML_EXTENSIONS = (".xlsx", ".xlsm")
# Реальні .xls - у cp1251, xlrd сам кодування не вгадує.
_XLS_ENCODING = "cp1251"

_BCHS_SHEET_NAME = "бчс"
_BCHS_HEADER_ROW = 2
# Колонка "ПО ДОКУМЕНТАХ НА ВИПЛАТИ" (рішення користувача), а не "ФАКТИЧНО"
# ("Завдання яке виконує військовослужбовець"). Заголовки - у перших рядках аркуша.
_DOCUMENT_TASK_HEADER = "бойове завдання яке виконує"
_TASK_HEADER_SEARCH_ROWS = 6
_DAY_FOLDER_RE = re.compile(r"^\d{2}\.\d{2}\.\d{4}$")


def _is_office_lock_file(path):
    return os.path.basename(path).startswith("~$")


class _XlsSheet:
    """Аркуш xlrd з інтерфейсом openpyxl (cell(row=, column=).value, max_row, max_column)."""

    def __init__(self, sheet, book):
        self._sheet, self._book = sheet, book
        self.title = sheet.name
        self.max_row, self.max_column = sheet.nrows, sheet.ncols

    def cell(self, row, column):
        r, c = row - 1, column - 1
        if r < 0 or c < 0 or r >= self.max_row or c >= self.max_column:
            return _Cell(None)
        cell = self._sheet.cell(r, c)
        if cell.ctype == xlrd.XL_CELL_DATE:
            return _Cell(xldate.xldate_as_datetime(cell.value, self._book.datemode))
        if cell.ctype in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK):
            return _Cell(None)
        return _Cell(cell.value)


class _Cell:
    __slots__ = ("value",)

    def __init__(self, value):
        self.value = value


class _XlsBook:
    def __init__(self, path):
        self._book = xlrd.open_workbook(path, encoding_override=_XLS_ENCODING)
        self.sheetnames = self._book.sheet_names()

    def __getitem__(self, title):
        return _XlsSheet(self._book.sheet_by_name(title), self._book)


class _XmlSheet:
    """Аркуш, прочитаний прямо з XML (utils/xlsx_patch.py), з інтерфейсом openpyxl."""

    def __init__(self, sheet):
        self.title = sheet.name
        self._values = sheet.values()
        self.max_row = max((row for row, _column in self._values), default=0)
        self.max_column = max((column for _row, column in self._values), default=0)

    def cell(self, row, column):
        return _Cell(self._values.get((row, column)))


class _XmlBook:
    """Лише аркуш БЧС - і розбирається одразу, щоб збій стався тут (_load тоді
    читає файл через openpyxl), а не посеред читання завдань."""

    def __init__(self, path):
        book = XlsxBook(path)
        self.sheetnames = book.sheet_names
        self._sheets = {title: _XmlSheet(book.sheet(title)) for title in self.sheetnames
                        if title.strip().lower() == _BCHS_SHEET_NAME}

    def __getitem__(self, title):
        return self._sheets[title]


def _load(path):
    """Книга (з XML, openpyxl чи обгортка xlrd) або None, якщо файл не
    читається. .xlsx читається прямо з XML: за місяць це сотні файлів БЧС, і
    openpyxl (стилі, усі аркуші) читав би їх хвилини, а XML - секунди (на
    реальних файлах результат той самий). Не вдалось - як раніше, openpyxl."""
    extension = os.path.splitext(path)[1].lower()
    if extension in _XML_EXTENSIONS:
        try:
            return _XmlBook(path)
        except Exception:  # нестандартний файл - нижче openpyxl
            pass
    try:
        if extension == _XLS_EXTENSION:
            return _XlsBook(path)
        with open(path, "rb") as handle, warnings.catch_warnings():
            # Реальні БЧС мають розширення Excel, яких openpyxl не знає
            # ("Data Validation extension ...") - на завдання це не впливає.
            warnings.simplefilter("ignore", UserWarning)
            return load_workbook(handle, data_only=True, read_only=False)
    except (ValueError, KeyError, BadZipFile, OSError, xlrd.XLRDError):
        return None


def _one_line(value):
    return " ".join(str(value or "").split()) or None


def _find_sheet(workbook, name):
    return next((workbook[title] for title in workbook.sheetnames if title.strip().lower() == name), None)


def _pib_column(sheet):
    for column in range(1, sheet.max_column + 1):
        value = sheet.cell(row=_BCHS_HEADER_ROW, column=column).value
        if isinstance(value, str) and "прізвищ" in value.strip().lower():
            return column
    return None


def _task_columns(sheet):
    """(рядок заголовка, колонка завдання) або None."""
    for row in range(1, min(sheet.max_row, _TASK_HEADER_SEARCH_ROWS) + 1):
        for column in range(1, sheet.max_column + 1):
            text = (_one_line(sheet.cell(row=row, column=column).value) or "").lower()
            if text.startswith(_DOCUMENT_TASK_HEADER):
                return row, column
    return None


def read_tasks_from_files(paths):
    """{pib_key(ПІБ): завдання} з аркушів БЧС файлів paths. Людина є у БЧС, а
    завдання порожнє - "" (не те саме, що людини немає зовсім: тоді й у
    ОБЛІК.xlsx клітинка порожня - рішення користувача). Людина в кількох
    файлах - перше заповнене."""
    tasks = {}
    for path in paths:
        workbook = _load(path)
        sheet = _find_sheet(workbook, _BCHS_SHEET_NAME) if workbook is not None else None
        found = _task_columns(sheet) if sheet is not None else None
        pib_column = _pib_column(sheet) if sheet is not None else None
        if found is None or pib_column is None:
            continue
        header_row, task_column = found
        for row in range(max(header_row, _BCHS_HEADER_ROW) + 1, sheet.max_row + 1):
            pib = sheet.cell(row=row, column=pib_column).value
            task = _one_line(sheet.cell(row=row, column=task_column).value) or ""
            key = pib_key(pib) if isinstance(pib, str) else ""
            if key and not tasks.get(key):
                tasks[key] = task
    return tasks


def spreadsheet_files(directory):
    return [
        path for path in sorted(glob.glob(os.path.join(directory, "*")))
        if os.path.isfile(path) and not _is_office_lock_file(path)
        and os.path.splitext(path)[1].lower() in SUPPORTED_EXTENSIONS
    ]


def day_folder(information_unit_dir, day):
    """Тека БЧС дня day (datetime): resources/information_unit/дд.мм.рррр."""
    return os.path.join(information_unit_dir, day.strftime("%d.%m.%Y"))


def _outside_signal_tasks(information_unit_dir, keep_file_name):
    """Завдання з файлів поза Signal: "Файл БЧС поза Signal", а якщо його не
    вказано - з усіх таблиць у корені теки information_unit."""
    files = spreadsheet_files(information_unit_dir) if os.path.isdir(information_unit_dir) else []
    if keep_file_name:
        wanted = keep_file_name.strip().casefold()
        files = [path for path in files if os.path.basename(path).casefold() == wanted]
    return read_tasks_from_files(files)


def collect_tasks(information_unit_dir, days, keep_file_name=""):
    """{pib_key(ПІБ): завдання} для колонки завдань ОБЛІК.xlsx: кожній людині -
    з найпізнішого дня days (datetime/date), у чиїй теці БЧС вона є (завдання
    порожнє - ""), а кого немає ніде - з файлів поза Signal."""
    tasks = {}
    for day in sorted(days, reverse=True):
        folder = day_folder(information_unit_dir, day)
        if os.path.isdir(folder):
            for key, task in read_tasks_from_files(spreadsheet_files(folder)).items():
                tasks.setdefault(key, task)
    for key, task in _outside_signal_tasks(information_unit_dir, keep_file_name).items():
        tasks.setdefault(key, task)
    return tasks


class BchsDayTasks:
    """Завдання людини для БР "вхід вихід" - з БЧС дня, на який вона заходить
    на позиції (тека resources/information_unit/дд.мм.рррр). Людини в БЧС цього
    дня немає (немає файлу підрозділу) - найближчий (за рівної відстані -
    пізніший) день, де вона є; ніде - файли поза Signal. Людина є, а завдання
    порожнє - "" (у БР "___"). Теки читаються один раз, коли знадобляться."""

    def __init__(self, information_unit_dir, keep_file_name=""):
        self._dir, self._keep_file_name = information_unit_dir, keep_file_name
        self._by_day, self._outside = None, None

    def _days(self):
        if self._by_day is None:
            self._by_day = {}
            if os.path.isdir(self._dir):
                for name in sorted(os.listdir(self._dir)):
                    path = os.path.join(self._dir, name)
                    if os.path.isdir(path) and _DAY_FOLDER_RE.match(name):
                        self._by_day[datetime.strptime(name, "%d.%m.%Y").date()] = read_tasks_from_files(
                            spreadsheet_files(path))
        return self._by_day

    def task_for(self, pib, day):
        """Завдання ("" - порожнє в БЧС) чи None - людини немає ніде."""
        key = pib_key(pib)
        target = day.date() if hasattr(day, "date") else day
        days = self._days()
        for candidate in sorted(days, key=lambda other: (abs((other - target).days), other < target)):
            if key in days[candidate]:
                return days[candidate][key]
        if self._outside is None:
            self._outside = _outside_signal_tasks(self._dir, self._keep_file_name)
        return self._outside.get(key)
