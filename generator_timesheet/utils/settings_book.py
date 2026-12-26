"""Книга налаштувань resources/НАЛАШТУВАННЯ.xlsx: читання й запис аркушів.

Усе, що користувач налаштовує під свій підрозділ і місяць (назви, номери
документів, підстави, списки людей), живе в цій книзі, а не в constants.py
чи data.json. Код оновлюється з публічного дзеркала через "git reset --hard"
(scripts/common.ps1), тож правка в constants.py зникла б при наступному
запуску START.bat, а теку resources/ git не чіпає. Excel до того ж звичніший
за JSON: немає ризику зламати файл зайвою комою.

Модуль лише цього проєкту (generator_timesheet): спільних модулів з іншими
проєктами немає (рішення користувача), тож тут його можна змінювати, не
оглядаючись на них. Які саме аркуші й колонки має книга - в
utils/project_settings.py, тут лише загальні правила:

- аркуш-таблиця: над таблицею - назва аркуша (темна смуга), підказка й, за
  потреби, кольорові групи колонок; далі - рядок заголовків і дані. Рядок
  заголовків при читанні шукається сам (серед перших рядків аркуша), тож
  користувач може змінити підказку чи висоту рядків, нічого не зламавши;
- колонки шукаються за назвою (без урахування регістру й зайвих пробілів),
  тож порядок колонок довільний, а зайві колонки (власні примітки
  користувача) ігноруються;
- рядок, у якому порожні всі відомі колонки, пропускається;
- помилка називає аркуш, рядок і колонку, щоб було ясно, що виправити.

Без залежностей від constants.py (його імпортує сам constants.py) - лише
openpyxl і colorama (червоне пояснення помилки, stop)."""
import colorsys
import math
import os
import re
import tempfile
from contextlib import contextmanager
from copy import copy
from dataclasses import dataclass
from datetime import date, datetime
from xml.etree import ElementTree

from colorama import Fore, Style
from openpyxl import Workbook, load_workbook
from openpyxl.comments import Comment
from openpyxl.formatting.formatting import ConditionalFormatting
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.styles.cell_style import StyleArray
from openpyxl.styles.colors import COLOR_INDEX
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.cell_range import MultiCellRange
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.hyperlink import Hyperlink

SETTINGS_FILE_NAME = "НАЛАШТУВАННЯ.xlsx"

# Види значень колонки/параметра.
TEXT = "text"  # рядок (число з клітинки теж стає рядком: 350 -> "350")
NUMBER_TEXT = "number_text"  # рядок, який записується числом, якщо це лише цифри (номер документа)
LINES = "lines"  # кілька рядків в одній клітинці (Alt+Enter) -> список рядків
LIST = "list"  # значення через кому -> список
INT = "int"  # ціле число чи None
BOOL = "bool"  # Так/Ні
DATE = "date"  # дата -> рядок "дд.мм.рррр"
DAY = "day"  # день місяця 1-31 чи PREVIOUS_MONTH_DAY
# Колір - сама заливка клітинки (користувач обирає її в Excel кнопкою "Колір
# заливки") -> "FFRRGGBB" чи None. Текст клітинки береться, лише якщо заливки
# немає, а вписано код кольору (напр. FFC000).
COLOR = "color"

YES = "Так"
NO = "Ні"
# Рядок "попередній" аркуша номерів документів - останній день місяця перед
# обраним (той самий "перехідний" день, що й колись у constants.py).
PREVIOUS_MONTH_DAY = "попередній"
DATE_FORMAT = "%d.%m.%Y"
# "dd.MM.yyyy", а не "dd.mm.yyyy": деякі програми перегляду читають "mm" як
# хвилини (див. generator_timesheet/constants.py::DATE_NUMBER_FORMAT).
EXCEL_DATE_FORMAT = "dd.MM.yyyy"

# Кольори ярликів аркушів (і розділів змісту на аркуші "Інструкція") - за
# тим, як часто й навіщо аркуш відкривають.
TAB_INFO = "1F3864"  # інструкція
TAB_MONTHLY = "548235"  # заповнюється щомісяця
TAB_REFERENCES = "2F5597"  # підстави, списки людей
TAB_REPORT = "C55A11"  # пункти й тексти рапорту
TAB_TEXTS = "7030A0"  # тексти документів
TAB_GENERAL = "7F7F7F"  # загальні назви

# Кольори груп колонок (смуга над заголовками), по черзі.
GROUP_COLORS = ("548235", "2F5597", "C55A11", "7030A0", "806000", "1F7A7A")

# Рядки аркуша-таблиці: 1 - назва, 2 - підказка, 3 - групи колонок,
# 4 - заголовки колонок, з 5 - дані.
TITLE_ROW = 1
HINT_ROW = 2
GROUP_ROW = 3
HEADER_ROW = 4
FIRST_DATA_ROW = 5
# Серед скількох перших рядків аркуша шукати рядок заголовків при читанні.
_HEADER_SEARCH_ROWS = 15
# Скільки рядків під заголовком покривають випадний список Так/Ні й підсвітка
# - із запасом на рядки, які користувач допише сам.
_VALIDATION_ROWS = 1000
# Скільки порожніх рядків з рамками лишати під даними - видно, куди дописувати.
_EMPTY_ROWS = 3
# Найменша ширина смуги з назвою й підказкою (у символах): вузька таблиця
# (одна-дві колонки) інакше дала б підказку стовпчиком у кілька слів.
_MIN_BANNER_WIDTH = 90
_DEFAULT_COLUMN_WIDTH = 8.43

_TITLE_FILL = PatternFill("solid", start_color="1F3864")
_HEADER_FILL = PatternFill("solid", start_color="D9E2F3")
_STRIPE_FILL = PatternFill("solid", start_color="F3F6FB")
_EDIT_FILL = PatternFill("solid", start_color="FFF8E1")
_LABEL_FILL = PatternFill("solid", start_color="EEF3FA")
_POINT_FILL = PatternFill("solid", start_color="FBE5D6")
_MUTED_FILL = PatternFill("solid", start_color="EDEDED")
_YES_FILL = PatternFill("solid", start_color="D8F0D2", end_color="D8F0D2")
_NO_FILL = PatternFill("solid", start_color="F2F2F2", end_color="F2F2F2")
_THIN = Side(style="thin", color="C9D1DC")
_BORDER = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_HEADER_BORDER = Border(left=_THIN, right=_THIN, top=_THIN, bottom=Side(style="medium", color="2F5597"))
_POINT_BORDER = Border(left=_THIN, right=_THIN, top=Side(style="medium", color="C55A11"), bottom=_THIN)

_TITLE_FONT = Font(bold=True, size=14, color="FFFFFF")
_HINT_FONT = Font(italic=True, size=10, color="595959")
_HEADER_FONT = Font(bold=True, color="1F3864")
_GROUP_FONT = Font(bold=True, color="FFFFFF")
_BOLD = Font(bold=True)
_POINT_FONT = Font(bold=True, color="843C0C")
_MUTED_FONT = Font(italic=True, color="7F7F7F")
_DIM_FONT = Font(color="A6A6A6")
_NOTE_FONT = Font(italic=True, size=10, color="595959")
_KEY_FONT = Font(size=9, color="8C8C8C")
_LINK_FONT = Font(color="0563C1", underline="single", bold=True)

_WRAP = Alignment(wrap_text=True, vertical="top")
_TOP = Alignment(vertical="top")
_LEFT = Alignment(horizontal="left", vertical="top")
_CENTER = Alignment(horizontal="center", vertical="top", wrap_text=True)
_HEADER_ALIGN = Alignment(horizontal="center", vertical="center", wrap_text=True)

_TRUE_WORDS = {"так", "т", "true", "yes", "y", "1", "+", "x", "х"}
_FALSE_WORDS = {"ні", "н", "false", "no", "n", "0", "-"}
_LIST_SEPARATORS_RE = re.compile(r"[,;\n]")
_DATE_TEXT_RE = re.compile(r"\d{1,2}\.\d{1,2}\.\d{4}")


class SettingsError(ValueError):
    """Помилка в книзі налаштувань. Текст - для користувача: де саме й що не так."""


class SettingsStop(SystemExit):
    """Зупинка програми через налаштування (stop). Пояснення вже надруковано
    червоним, тож Python його вдруге не друкує, а лише завершується з кодом 1;
    str() - те саме пояснення (тести)."""

    def __init__(self, message):
        super().__init__(1)
        self.message = message

    def __str__(self):
        return self.message


def stop(problem, steps=()):
    """SettingsStop (raise stop(...)) з поясненням, надрукованим червоним: що
    не так (problem) і пронумеровані кроки, що зробити (steps). Колись
    SystemExit друкував текст білим, а червоним лаунчер
    (scripts/launcher.ps1) писав лише "Програма завершилась з помилкою", -
    і користувач, який читає тільки червоне, не знав, що робити."""
    lines = ["ПОМИЛКА В НАЛАШТУВАННЯХ - програму зупинено.", problem]
    if steps:
        lines.append("Що зробити:")
        lines.extend(f"  {number}. {step}" for number, step in enumerate(steps, start=1))
    message = "\n".join(lines)
    print(Fore.RED + message + Style.RESET_ALL)
    return SettingsStop(message)


def fix_in_book_steps(settings_path):
    """Кроки для помилки в самій книзі: текст помилки вже називає аркуш,
    рядок і колонку."""
    return (
        f"Відкрийте {settings_path} в Excel.",
        "Знайдіть аркуш, рядок і колонку, названі вище, і впишіть правильне значення.",
        "Збережіть файл, закрийте Excel і запустіть програму ще раз.",
    )


@dataclass(frozen=True)
class Column:
    """Колонка аркуша-таблиці. key - ключ у словнику рядка, header - заголовок
    у книзі. required - колонка мусить бути в аркуші; nonempty - клітинка
    мусить бути заповнена в кожному непорожньому рядку. default - значення
    порожньої клітинки BOOL-колонки. note - підказка (примітка до заголовка).
    choices - випадний список у клітинках (вписати інше теж можна). group -
    назва групи колонок (кольорова смуга над заголовками); center -
    вирівнювання по центру. span - скільки колонок аркуша займає колонка
    (об'єднані клітинки): так широка колонка однієї таблиці не розтягує вузьку
    колонку іншої таблиці того самого аркуша; width тоді - її загальна ширина.
    aliases - колишні заголовки: книга, записана до перейменування колонки,
    читається так само."""
    key: str
    header: str
    kind: str = TEXT
    required: bool = True
    nonempty: bool = False
    default: object = None
    width: int = 18
    wrap: bool = False
    note: str = ""
    choices: tuple = ()
    group: str = ""
    center: bool = False
    span: int = 1
    aliases: tuple = ()


@dataclass(frozen=True)
class Setting:
    """Параметр аркуша "Назва | Значення | Пояснення | Параметр". key -
    незмінна технічна назва (за нею параметр і шукається), label - зрозуміла
    назва для людини. required - параметр мусить бути в аркуші й мати значення."""
    key: str
    kind: str = TEXT
    required: bool = True
    note: str = ""
    label: str = ""


def location(sheet_name, row=None, header=None):
    """'НАЛАШТУВАННЯ.xlsx, аркуш "Х", рядок 5, колонка "У"' - для повідомлень."""
    parts = [SETTINGS_FILE_NAME, f'аркуш "{sheet_name}"']
    if row is not None:
        parts.append(f"рядок {row}")
    if header is not None:
        parts.append(f'колонка "{header}"')
    return ", ".join(parts)


def _normalize_header(value):
    return " ".join(str(value).split()).casefold() if value is not None else ""


def normalize_name(value):
    """Назва для порівняння (групи підстав, книги тощо): регістр і зайві
    пробіли не важать."""
    return " ".join(str(value).split()).casefold()


def is_blank(value):
    return value is None or (isinstance(value, str) and not value.strip())


def cell_text(value):
    """Текст клітинки: None -> "", 350 -> "350", 350.0 -> "350", дата ->
    "дд.мм.рррр", рядок - без зайвих пробілів на краях і з переносом рядка
    "\\n" (Excel на Windows інколи зберігає "\\r\\n")."""
    if value is None:
        return ""
    if isinstance(value, bool):
        return YES if value else NO
    if isinstance(value, datetime):
        return value.strftime(DATE_FORMAT)
    if isinstance(value, date):
        return value.strftime(DATE_FORMAT)
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    if isinstance(value, (int, float)):
        return str(value)
    return str(value).replace("\r\n", "\n").replace("\r", "\n").strip()


def split_list(text):
    """"А, Б; В" -> ["А", "Б", "В"] (кома, крапка з комою чи новий рядок)."""
    return [item.strip() for item in _LIST_SEPARATORS_RE.split(text or "") if item.strip()]


def parse_value(raw, kind, where, default=None):
    """Значення клітинки raw як kind. where - місце для повідомлення про помилку."""
    if kind in (TEXT, NUMBER_TEXT):
        return cell_text(raw)
    if kind == LINES:
        return [line.strip() for line in cell_text(raw).split("\n") if line.strip()]
    if kind == LIST:
        return split_list(cell_text(raw))
    if kind == INT:
        return _parse_int(raw, where)
    if kind == BOOL:
        return _parse_bool(raw, where, default)
    if kind == DATE:
        return _parse_date(raw, where)
    if kind == DAY:
        return _parse_day(raw, where)
    if kind == COLOR:
        return raw or None
    raise ValueError(f"Невідомий вид значення {kind!r}")


def _parse_int(raw, where):
    if is_blank(raw):
        return None
    if isinstance(raw, bool):
        raise SettingsError(f"{where}: очікується ціле число, а не {cell_text(raw)!r}.")
    if isinstance(raw, int):
        return raw
    if isinstance(raw, float) and raw.is_integer():
        return int(raw)
    text = cell_text(raw)
    if re.fullmatch(r"[+-]?\d+", text):
        return int(text)
    raise SettingsError(f"{where}: очікується ціле число, а не {text!r}.")


def _parse_bool(raw, where, default):
    if is_blank(raw):
        return default
    if isinstance(raw, bool):
        return raw
    word = cell_text(raw).casefold()
    if word in _TRUE_WORDS:
        return True
    if word in _FALSE_WORDS:
        return False
    raise SettingsError(f'{where}: очікується "{YES}" або "{NO}", а не {cell_text(raw)!r}.')


def _parse_date(raw, where):
    if is_blank(raw):
        return None
    if isinstance(raw, (datetime, date)):
        return raw.strftime(DATE_FORMAT)
    text = cell_text(raw)
    if _DATE_TEXT_RE.fullmatch(text):
        try:
            return datetime.strptime(text, DATE_FORMAT).strftime(DATE_FORMAT)
        except ValueError:
            pass
    raise SettingsError(f"{where}: очікується дата дд.мм.рррр, а не {text!r}.")


def _parse_day(raw, where):
    if is_blank(raw):
        return None
    text = cell_text(raw)
    if text.casefold().startswith("попер"):
        return PREVIOUS_MONTH_DAY
    day = _parse_int(raw, where) if re.fullmatch(r"\d+", text) else None
    if day == 0:
        return PREVIOUS_MONTH_DAY
    if day is not None and 1 <= day <= 31:
        return day
    raise SettingsError(f'{where}: очікується день місяця 1-31 або "{PREVIOUS_MONTH_DAY}", а не {text!r}.')


# ---------------------------------------------------------------- читання


@contextmanager
def open_for_reading(path):
    """Книга лише для читання (значення формул - останні збережені Excel).
    Закривається після блоку with разом із файлом, відкритим тут власним
    дескриптором: у read-only режимі openpyxl не закриває аркуш, рядки якого
    перебрали не до кінця (напр. next(iter_rows(...))), - у Python 3.12 він
    висить у циклі посилань до збирання сміття, і поки його не прибрано,
    файл відкритий, а Windows не дає save_workbook його замінити."""
    try:
        handle = open(path, "rb")
    except PermissionError as error:
        raise SettingsError(f"Не вдалося відкрити {path}: файл зайнятий іншою програмою.") from error
    except OSError as error:
        raise SettingsError(f"Не вдалося відкрити {path} як книгу Excel: {error}") from error
    with handle:
        try:
            workbook = load_workbook(handle, read_only=True, data_only=True)
        except Exception as error:
            raise SettingsError(f"Не вдалося відкрити {path} як книгу Excel: {error}") from error
        try:
            yield workbook
        finally:
            workbook.close()


def find_sheet(workbook, sheet_name):
    """Аркуш за назвою без урахування регістру й зайвих пробілів, або None."""
    wanted = normalize_name(sheet_name)
    for name in workbook.sheetnames:
        if normalize_name(name) == wanted:
            return workbook[name]
    return None


def _require_sheet(workbook, sheet_name):
    sheet = find_sheet(workbook, sheet_name)
    if sheet is None:
        raise SettingsError(
            f'{SETTINGS_FILE_NAME}: немає аркуша "{sheet_name}". Наявні аркуші: {", ".join(workbook.sheetnames)}.'
        )
    return sheet


def _header_names(column):
    """Заголовки, під якими колонка буває в книзі: теперішній і колишні."""
    return {_normalize_header(name) for name in (column.header, *column.aliases)}


def _column_positions(sheet_name, header_values, columns):
    normalized = [_normalize_header(value) for value in header_values]
    positions = {}
    for column in columns:
        names = _header_names(column)
        index = next((i for i, value in enumerate(normalized) if value in names), None)
        if index is None:
            if column.required:
                raise SettingsError(f'{location(sheet_name)}: немає колонки "{column.header}" у рядку заголовків.')
            continue
        positions[column.key] = index
    return positions


def _find_header(sheet, label, columns, first_row=1, last_row=None):
    """(номер рядка заголовків, {key колонки: індекс}) - перший серед перших
    рядків таблиці (з first_row), де є заголовки всіх обов'язкових колонок (над
    таблицею - назва й підказка). Такого рядка немає - помилка з назвою колонки,
    якої бракує в найповнішому з рядків-кандидатів."""
    wanted = [_header_names(column) for column in columns if column.required]
    best_values, best_found = (), -1
    search_last = first_row + _HEADER_SEARCH_ROWS - 1
    if last_row is not None:
        search_last = min(search_last, last_row)
    # Рядки - одразу списком: недочитаний генератор книги read-only тримав би
    # файл відкритим до прибирання сміття, і Windows не дала б його перезаписати.
    rows = list(sheet.iter_rows(min_row=first_row, max_row=search_last, values_only=True))
    for row_number, values in enumerate(rows, start=first_row):
        present = {_normalize_header(value) for value in values}
        found = sum(1 for names in wanted if names & present)
        if found == len(wanted):
            return row_number, _column_positions(label, values, columns)
        if found > best_found:
            best_values, best_found = values, found
    _column_positions(label, best_values, columns)
    raise SettingsError(f"{location(label)}: не знайдено рядка із заголовками колонок.")


# ---------------------------------------------------------------- кілька таблиць на аркуші

# Таблиця на аркуші з кількома таблицями починається з кольорової смуги
# "■ Назва таблиці" у колонці A (далі - підказка, заголовки, рядки) і триває до
# смуги наступної таблиці. За назвою в смузі програма таблицю й шукає, тож її,
# як і заголовки колонок, не змінюють; дописати після назви своє пояснення
# можна (_matches_band).
SECTION_MARK = "■"


def section_band_text(name):
    return f"{SECTION_MARK} {name}"


def _band_name(value):
    if isinstance(value, str):
        text = value.strip()
        if text.startswith(SECTION_MARK):
            return normalize_name(text[len(SECTION_MARK):])
    return None


def _band_texts(sheet):
    """[(номер рядка, текст смуги "■ ...")] аркуша - у колонці A."""
    rows = list(sheet.iter_rows(min_col=1, max_col=1, values_only=True))
    return [(row_number, values[0].strip()) for row_number, values in enumerate(rows, start=1)
            if values and _band_name(values[0]) is not None]


def _bands(sheet):
    """{назва таблиці (нормалізована): номер рядка її смуги} на аркуші."""
    bands = {}
    for row_number, text in _band_texts(sheet):
        bands.setdefault(_band_name(text), row_number)
    return bands


def _matches_band(name, wanted):
    """Смуга з назвою name - таблиця wanted (обидві нормалізовані): та сама
    назва або назва з дописаним після неї поясненням (далі - не літера й не
    цифра): "■ Не подаються в БЧС і не повинно бути error_mis_statuses"."""
    return name == wanted or (name.startswith(wanted) and not name[len(wanted)].isalnum())


def _band_row(bands, wanted):
    """Рядок смуги таблиці wanted (bands - _bands): точна назва, а якщо її
    немає - єдина смуга з дописаним поясненням (_matches_band). Реальний
    випадок: користувач дописав пояснення до назви таблиці, і програма її не
    бачила - люди з неї не враховувались, а книгу, як "старого вигляду",
    переписувало без них."""
    if wanted in bands:
        return bands[wanted]
    rows = [row for name, row in bands.items() if _matches_band(name, wanted)]
    return rows[0] if len(rows) == 1 else None


def table_label(sheet_name, section=None):
    """Аркуш (і таблиця на ньому) для повідомлень: location(table_label(...))
    дає 'аркуш "Люди", таблиця "Ліміт категорії 100"'."""
    return f'{sheet_name}", таблиця "{section}' if section else sheet_name


def locate_table(workbook, sheet_name, section=None, legacy_sheet=None):
    """(аркуш, підпис для повідомлень, перший рядок, останній рядок чи None) -
    де в книзі таблиця, або None, якщо її немає.

    section=None - уся таблиця аркуша sheet_name (аркуш з однією таблицею).
    Інакше - таблиця зі смугою "■ section" на аркуші sheet_name (sheet_name=None -
    на будь-якому аркуші: так один проєкт читає таблицю книги іншого, не
    знаючи, на якому вона аркуші); немає - аркуш legacy_sheet (типово -
    аркуш з назвою section) без смуг: книга, записана, коли кожна таблиця
    мала власний аркуш."""
    if section is None:
        sheet = find_sheet(workbook, sheet_name)
        return (sheet, sheet_name, 1, None) if sheet is not None else None
    candidates = [sheet for sheet in ([find_sheet(workbook, sheet_name)] if sheet_name else workbook.worksheets)
                  if sheet is not None]
    wanted = normalize_name(section)
    # Спершу точна назва на всіх аркушах, лише потім - з дописаним поясненням.
    for find in (lambda bands: bands.get(wanted), lambda bands: _band_row(bands, wanted)):
        for sheet in candidates:
            bands = _bands(sheet)
            start = find(bands)
            if start is not None:
                following = [row for row in bands.values() if row > start]
                return sheet, table_label(sheet.title, section), start + 1, (min(following) - 1 if following else None)
    legacy = find_sheet(workbook, legacy_sheet or section)
    if legacy is not None and not _bands(legacy):
        return legacy, legacy.title, 1, None
    return None


def has_table(workbook, sheet_name, section=None, legacy_sheet=None):
    return locate_table(workbook, sheet_name, section, legacy_sheet) is not None


def _require_table(workbook, sheet_name, section, legacy_sheet):
    located = locate_table(workbook, sheet_name, section, legacy_sheet)
    if located is None:
        if section is None:
            _require_sheet(workbook, sheet_name)
        raise SettingsError(
            f'{SETTINGS_FILE_NAME}: немає таблиці "{section}" (смуга "{section_band_text(section)}" на аркуші '
            f'"{sheet_name}").'
        )
    return located


def missing_tables(path, tables):
    """Таблиці tables ([(аркуш, назва таблиці чи None), ...]), яких у книзі path
    немає саме в теперішньому вигляді (на своєму аркуші зі смугою)."""
    with open_for_reading(path) as workbook:
        missing = []
        for sheet_name, section in tables:
            sheet = find_sheet(workbook, sheet_name)
            if sheet is None or (section is not None and _band_row(_bands(sheet), normalize_name(section)) is None):
                missing.append((sheet_name, section))
    return missing


def unknown_bands(path, tables):
    """[(аркуш, текст смуги)] - смуги "■ ..." на аркушах таблиць tables, яких
    не впізнає жодна з цих таблиць (_matches_band): назву таблиці змінено так,
    що програма її не знаходить, чи це власна таблиця користувача. Під час
    переписування книги (оновлення вигляду) такі таблиці зникли б."""
    wanted_by_sheet = {}
    for sheet_name, section in tables:
        if section is not None:
            wanted_by_sheet.setdefault(sheet_name, []).append(normalize_name(section))
    unknown = []
    with open_for_reading(path) as workbook:
        for sheet_name, wanted in wanted_by_sheet.items():
            sheet = find_sheet(workbook, sheet_name)
            if sheet is None:
                continue
            unknown.extend((sheet_name, text) for _row, text in _band_texts(sheet)
                           if not any(_matches_band(_band_name(text), name) for name in wanted))
    return unknown


def check_before_rewrite(path, missing, unknown):
    """Чи можна переписати книгу path (оновити її вигляд), коли в ній немає
    таблиць missing (missing_tables), а є невідомі смуги unknown
    (unknown_bands): без невідомих - так. Невідома смуга на аркуші таблиці,
    якої немає, - найімовірніше, це вона з іншою назвою, і її дані не
    читаються: зупинка з поясненням (stop). Інакше - червоне попередження й
    False: книга лишається як є, бо переписування стерло б ці таблиці."""
    if not unknown:
        return True
    missing_sheets = {sheet_name for sheet_name, _section in missing}
    renamed = [(sheet_name, text) for sheet_name, text in unknown if sheet_name in missing_sheets]
    if renamed:
        renamed_sheets = {sheet_name for sheet_name, _text in renamed}
        expected = _quoted(section_band_text(section) for sheet_name, section in missing
                           if section and sheet_name in renamed_sheets)
        raise stop(
            f"У {path} (аркуш {_quoted(sorted(renamed_sheets))}) немає таблиці {expected}, а є таблиця "
            f"{_quoted(text for _sheet_name, text in renamed)}, якої програма не знає. Якщо це та сама таблиця з "
            "іншою назвою, її дані зараз не враховуються.",
            (f"Відкрийте {path} в Excel.",
             f"Поверніть таблиці назву {expected} - після неї можна дописати своє пояснення. Якщо ж це ваша "
             f"власна таблиця, приберіть з її назви знак {SECTION_MARK}.",
             "Збережіть файл, закрийте Excel і запустіть програму ще раз."),
        )
    print(Fore.RED + f"{path}: вигляд книги не оновлено - таблиці {_quoted(text for _sheet, text in unknown)}, яких "
                     "програма не знає, при цьому зникли б. Таблиці, яких у книзі ще немає, поки беруться стандартні."
          + Style.RESET_ALL)
    return False


def _quoted(texts):
    return ", ".join(f'"{text}"' for text in texts)


def read_rows(workbook, sheet_name, columns, *, optional_sheet=False, section=None, legacy_sheet=None):
    """[(номер рядка, {key: значення}), ...] - непорожні рядки таблиці (аркуша
    sheet_name чи, з section, таблиці "■ section" на ньому - locate_table).
    Колонки, якої немає в таблиці (required=False), у словнику рядка мають
    значення порожньої клітинки. COLOR-колонка - колір заливки клітинки (рядок,
    де заповнено лише її, все одно порожній). Таблиці немає: optional_sheet -
    [], інакше помилка."""
    if optional_sheet and not has_table(workbook, sheet_name, section, legacy_sheet):
        return []
    sheet, label, first_row, last_row = _require_table(workbook, sheet_name, section, legacy_sheet)
    header_row, positions = _find_header(sheet, label, columns, first_row, last_row)
    color_keys = [column.key for column in columns if column.key in positions and column.kind == COLOR]
    result = []
    rows = list(sheet.iter_rows(min_row=header_row + 1, max_row=last_row, values_only=not color_keys))
    for row_number, cells in enumerate(rows, start=header_row + 1):
        values = tuple(getattr(cell, "value", None) for cell in cells) if color_keys else cells
        raw = {key: (values[index] if index < len(values) else None) for key, index in positions.items()}
        if all(is_blank(value) for value in raw.values()):
            continue
        for key in color_keys:
            index = positions[key]
            raw[key] = cell_fill_color(cells[index] if index < len(cells) else None, workbook) or _hex_color(raw[key])
        parsed = {}
        for column in columns:
            where = location(label, row_number, column.header)
            value = parse_value(raw.get(column.key), column.kind, where, column.default)
            if column.nonempty and value in (None, "", []):
                raise SettingsError(f"{where}: клітинка не може бути порожньою.")
            parsed[column.key] = value
        result.append((row_number, parsed))
    return result


_HEX_RE = re.compile(r"#?(?:[0-9A-Fa-f]{2})?([0-9A-Fa-f]{6})")
# Порядок кольорів теми, як на них посилається клітинка (індекс): світлий і
# темний основні - навпаки, ніж у самому файлі теми.
_THEME_ORDER = ("lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6",
                "hlink", "folHlink")
_THEME_NS = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}


def _hex_color(text):
    """Код кольору, вписаний текстом (FFC000, #FFC000, FFFFC000) -> "FFRRGGBB"."""
    match = _HEX_RE.fullmatch(cell_text(text))
    return f"FF{match.group(1).upper()}" if match else None


def _theme_palette(workbook):
    """Кольори теми книги (Excel пропонує їх верхніми рядками палітри "Колір
    заливки") - 6-значні коди за індексом теми."""
    cached = getattr(workbook, "_settings_theme_palette", None)
    if cached is not None:
        return cached
    palette = []
    try:
        root = ElementTree.fromstring(workbook.loaded_theme)
        scheme = root.find(".//a:clrScheme", _THEME_NS)
        for name in _THEME_ORDER:
            element = scheme.find(f"a:{name}", _THEME_NS)
            value = None
            if element is not None and len(element):
                value = element[0].get("val") if element[0].tag.endswith("srgbClr") else element[0].get("lastClr")
            palette.append(value or "000000")
    except (AttributeError, TypeError, ElementTree.ParseError):
        palette = []
    try:
        workbook._settings_theme_palette = palette
    except AttributeError:
        pass
    return palette


def _apply_tint(hex_color, tint):
    """Відтінок кольору теми (світліше/темніше), як рахує Excel: tint < 0 -
    темніше, > 0 - світліше."""
    red, green, blue = (int(hex_color[index:index + 2], 16) / 255 for index in (0, 2, 4))
    hue, lightness, saturation = colorsys.rgb_to_hls(red, green, blue)
    lightness = lightness * (1 + tint) if tint < 0 else lightness * (1 - tint) + tint
    return "".join(f"{round(part * 255):02X}" for part in colorsys.hls_to_rgb(hue, lightness, saturation))


def cell_fill_color(cell, workbook=None):
    """Колір заливки клітинки "FFRRGGBB" чи None (без заливки). Розуміє всі
    способи, якими Excel зберігає колір: код RGB, колір теми з відтінком і
    колір зі старої палітри (indexed)."""
    fill = getattr(cell, "fill", None)
    if fill is None or getattr(fill, "fill_type", None) in (None, "none"):
        return None
    color = fill.fgColor
    if color.type == "rgb" and isinstance(color.rgb, str) and len(color.rgb) >= 6:
        return f"FF{color.rgb[-6:].upper()}"
    if color.type == "indexed" and isinstance(color.indexed, int) and 0 <= color.indexed < len(COLOR_INDEX):
        return f"FF{COLOR_INDEX[color.indexed][-6:].upper()}"
    if color.type == "theme" and workbook is not None:
        palette = _theme_palette(workbook)
        if isinstance(color.theme, int) and 0 <= color.theme < len(palette):
            return f"FF{_apply_tint(palette[color.theme], color.tint or 0)}"
    return None


KEY_HEADER = "Параметр"
VALUE_HEADER = "Значення"
LABEL_HEADER = "Назва"
NOTE_HEADER = "Пояснення"
# Колонки, за якими програма знаходить параметр таблиці параметрів, і всі її
# колонки (щоб дописати рядок у наявну книгу - append_row).
KEY_VALUE_COLUMNS = (Column("key", KEY_HEADER), Column("value", VALUE_HEADER))
SETTING_COLUMNS = (Column("label", LABEL_HEADER, required=False), *KEY_VALUE_COLUMNS,
                   Column("note", NOTE_HEADER, required=False))


def read_settings_sheet(workbook, sheet_name, settings, *, section=None, legacy_sheet=None):
    """{key: значення} таблиці параметрів за списком settings. Невідомі
    параметри ігноруються; відсутній чи порожній обов'язковий - помилка;
    відсутній необов'язковий - як порожня клітинка."""
    label, raw_values = _key_values(workbook, sheet_name, section, legacy_sheet)
    result = {}
    for setting in settings:
        row_number, raw = raw_values.get(setting.key, (None, None))
        where = location(label, row_number, VALUE_HEADER) if row_number else location(label)
        named = f'"{setting.label}" ({setting.key})' if setting.label else f'"{setting.key}"'
        if setting.required and row_number is None:
            raise SettingsError(f"{location(label)}: немає рядка з параметром {named}.")
        value = parse_value(raw, setting.kind, f"{where} ({setting.key})")
        if setting.required and value in (None, "", []):
            hint = f" Що вписати: {setting.note}" if setting.note else ""
            raise SettingsError(f"{where}: параметр {named} не може бути порожнім.{hint}")
        result[setting.key] = value
    return result


def _key_values(workbook, sheet_name, section=None, legacy_sheet=None):
    """(підпис для повідомлень, {параметр: (номер рядка, сире значення)}) -
    усі рядки таблиці параметрів (колонки "Параметр" і "Значення"; повторений
    параметр - помилка)."""
    sheet, label, first_row, last_row = _require_table(workbook, sheet_name, section, legacy_sheet)
    header_row, positions = _find_header(sheet, label, KEY_VALUE_COLUMNS, first_row, last_row)
    result = {}
    rows = list(sheet.iter_rows(min_row=header_row + 1, max_row=last_row, values_only=True))
    for row_number, values in enumerate(rows, start=header_row + 1):
        key = cell_text(values[positions["key"]] if positions["key"] < len(values) else None)
        raw = values[positions["value"]] if positions["value"] < len(values) else None
        if not key:
            if not is_blank(raw):
                raise SettingsError(f"{location(label, row_number)}: значення без назви параметра (колонка \"{KEY_HEADER}\").")
            continue
        if key in result:
            raise SettingsError(f'{location(label, row_number)}: параметр "{key}" уже є в рядку {result[key][0]}.')
        result[key] = (row_number, raw)
    return label, result


def read_key_values(workbook, sheet_name, *, section=None, legacy_sheet=None):
    """{параметр: (номер рядка, сире значення)} таблиці параметрів."""
    return _key_values(workbook, sheet_name, section, legacy_sheet)[1]


def read_texts(workbook, sheet_name, *, section=None, legacy_sheet=None):
    """{параметр: текст} - усі параметри таблиці текстів (тексти документів:
    набір ключів довільний, перевіряє вже сам код, що їх використовує)."""
    raw_values = read_key_values(workbook, sheet_name, section=section, legacy_sheet=legacy_sheet)
    return {key: cell_text(raw) for key, (_row, raw) in raw_values.items()}


# ---------------------------------------------------------------- запис


def new_workbook():
    workbook = Workbook()
    workbook.remove(workbook.active)
    return workbook


def _set_cell(cell, value, kind):
    if value is None or value == [] or value == "" or kind == COLOR:
        return
    if kind == BOOL:
        cell.value = YES if value else NO
    elif kind == LINES:
        _set_text(cell, "\n".join(value) if isinstance(value, (list, tuple)) else str(value))
    elif kind == LIST:
        _set_text(cell, ", ".join(str(item) for item in value) if isinstance(value, (list, tuple)) else str(value))
    elif kind == DATE:
        try:
            cell.value = datetime.strptime(str(value), DATE_FORMAT)
            cell.number_format = EXCEL_DATE_FORMAT
        except ValueError:
            _set_text(cell, str(value))
    elif kind == DAY:
        cell.value = value
    elif kind == NUMBER_TEXT and isinstance(value, str) and value.isdigit() and str(int(value)) == value:
        cell.value = int(value)
    elif kind in (INT, NUMBER_TEXT) and not isinstance(value, str):
        cell.value = value
    else:
        _set_text(cell, str(value))


def _set_text(cell, text):
    cell.value = text
    # Текст, що починається з "=", openpyxl інакше записав би як формулу.
    if text.startswith("="):
        cell.data_type = "s"


def _new_sheet(workbook, sheet_name, tab_color, index=None):
    sheet = workbook.create_sheet(sheet_name, index)
    if tab_color:
        sheet.sheet_properties.tabColor = tab_color
    sheet.sheet_view.showGridLines = False
    sheet.sheet_view.zoomScale = 110
    sheet.page_setup.orientation = "landscape"
    sheet.page_setup.fitToWidth = 1
    sheet.page_setup.fitToHeight = 0
    sheet.sheet_properties.pageSetUpPr.fitToPage = True
    return sheet


def _text_height(text, width_chars, line_height=15):
    """Орієнтовна висота рядка для тексту з переносами в клітинці шириною
    width_chars символів (об'єднані клітинки Excel сам не підганяє)."""
    lines = sum(max(1, math.ceil(len(part) / max(width_chars, 10))) for part in str(text).split("\n"))
    return max(line_height + 4, lines * line_height + 6)


def _banner_columns(column_count, total_width):
    """Скільки колонок займає смуга назви й підказки: уся таблиця, а вузька -
    ще кілька порожніх колонок праворуч (до _MIN_BANNER_WIDTH символів)."""
    extra = max(0, math.ceil((_MIN_BANNER_WIDTH - total_width) / _DEFAULT_COLUMN_WIDTH))
    return max(column_count, 1) + extra, max(total_width, _MIN_BANNER_WIDTH)


def _merged_text_row(sheet, row, text, span, width, *, font, fill=None, height=None, line_height=14):
    if span > 1:
        sheet.merge_cells(start_row=row, start_column=1, end_row=row, end_column=span)
    cell = sheet.cell(row=row, column=1)
    _set_text(cell, text)
    cell.font = font
    cell.alignment = Alignment(wrap_text=True, vertical="center", indent=1)
    if fill is not None:
        for column in range(1, span + 1):
            sheet.cell(row=row, column=column).fill = fill
    sheet.row_dimensions[row].height = height or _text_height(text, width * 1.05, line_height=line_height)


def _write_banner(sheet, title, hint, column_count, total_width):
    """Рядки 1-2: назва аркуша (темна смуга) і підказка (курсив) на всю ширину таблиці."""
    span, width = _banner_columns(column_count, total_width)
    _merged_text_row(sheet, TITLE_ROW, title, span, width, font=_TITLE_FONT, fill=_TITLE_FILL, height=30)
    if hint:
        _merged_text_row(sheet, HINT_ROW, hint, span, width, font=_HINT_FONT)
    else:
        sheet.row_dimensions[HINT_ROW].height = 6


def _starts(columns):
    """Номер першої колонки аркуша кожної колонки таблиці (з урахуванням span)."""
    starts, position = [], 1
    for column in columns:
        starts.append(position)
        position += column.span
    return starts


def _total_span(columns):
    return sum(column.span for column in columns)


def _merge_span(sheet, row, start, column):
    if column.span > 1:
        sheet.merge_cells(start_row=row, start_column=start, end_row=row, end_column=start + column.span - 1)


def _write_groups(sheet, columns, row=GROUP_ROW):
    """Рядок кольорових груп колонок (сусідні колонки з тією самою group -
    одна об'єднана смуга). Без груп - вузький порожній рядок-відступ.
    Повертає True, якщо групи є."""
    if not any(column.group for column in columns):
        sheet.row_dimensions[row].height = 6
        return False
    starts = _starts(columns)
    colors, start = {}, 0
    while start < len(columns):
        group = columns[start].group
        end = start
        while end + 1 < len(columns) and columns[end + 1].group == group:
            end += 1
        if group:
            fill = PatternFill("solid", start_color=colors.setdefault(group, GROUP_COLORS[len(colors) % len(GROUP_COLORS)]))
            first_column, last_column = starts[start], starts[end] + columns[end].span - 1
            if last_column > first_column:
                sheet.merge_cells(start_row=row, start_column=first_column, end_row=row, end_column=last_column)
            cell = sheet.cell(row=row, column=first_column, value=group)
            cell.font = _GROUP_FONT
            cell.alignment = _HEADER_ALIGN
            for index in range(first_column, last_column + 1):
                sheet.cell(row=row, column=index).fill = fill
        start = end + 1
    sheet.row_dimensions[row].height = 22
    return True


# Розмір примітки до заголовка колонки (пояснення колонки), пікселі.
_NOTE_WIDTH = 360
_NOTE_HEIGHT = 160


def _note(text):
    comment = Comment(text, "НАЛАШТУВАННЯ")
    comment.width, comment.height = _NOTE_WIDTH, _NOTE_HEIGHT
    return comment


def _write_header(sheet, columns, row=HEADER_ROW):
    for start, column in zip(_starts(columns), columns):
        _merge_span(sheet, row, start, column)
        for index in range(start, start + column.span):
            sheet.cell(row=row, column=index).fill = _HEADER_FILL
            sheet.cell(row=row, column=index).border = _HEADER_BORDER
        cell = sheet.cell(row=row, column=start, value=column.header)
        cell.font = _HEADER_FONT
        cell.alignment = _HEADER_ALIGN
        if column.note:
            cell.comment = _note(column.note)
    lines = max((math.ceil(len(column.header) * 1.1 / max(column.width - 1, 4)) for column in columns), default=1)
    sheet.row_dimensions[row].height = max(32, lines * 15 + 8)


def column_position(columns, key):
    """Номер колонки аркуша (1 - A), з якої починається колонка key таблиці
    columns (з урахуванням span попередніх колонок)."""
    return next(start for start, column in zip(_starts(columns), columns) if column.key == key)


def _set_widths(sheet, tables):
    """Ширини колонок аркуша для всіх його таблиць tables ([columns, ...]): у
    таблиць аркуша спільні колонки, тож ширина - найбільша з колонок, що
    займають одну колонку аркуша. Колонці на кілька колонок (span) бракує
    ширини - її додає остання з її колонок аркуша, ширини якої не задає жодна
    інша таблиця (а немає такої - просто остання)."""
    widths = {}
    for columns in tables:
        for start, column in zip(_starts(columns), columns):
            if column.span == 1:
                widths[start] = max(widths.get(start, 0), column.width)
    fixed = set(widths)
    for columns in tables:
        for start, column in zip(_starts(columns), columns):
            if column.span == 1:
                continue
            covered = range(start, start + column.span)
            missing = column.width - sum(widths.get(index, _DEFAULT_COLUMN_WIDTH) for index in covered)
            if missing > 0:
                free = [index for index in covered if index not in fixed]
                target = free[-1] if free else covered[-1]
                widths[target] = widths.get(target, _DEFAULT_COLUMN_WIDTH) + missing
    for index, width in widths.items():
        sheet.column_dimensions[get_column_letter(index)].width = width


def _list_formula(options):
    """Формула випадного списку або None, якщо варіанти туди не вміщаються
    (Excel приймає не більше 255 символів)."""
    formula = '"' + ",".join(str(option).replace('"', '""') for option in options) + '"'
    return formula if len(formula) <= 255 else None


def _add_validations(sheet, columns, first_row, last_row):
    """Випадні списки (BOOL - "Так/Ні", choices) і кольори "Так/Ні" для
    рядків first_row..last_row таблиці."""
    for index, column in zip(_starts(columns), columns):
        options = (YES, NO) if column.kind == BOOL else column.choices
        letter = get_column_letter(index)
        cells = f"{letter}{first_row}:{letter}{last_row}"
        formula = _list_formula(options) if options else None
        if formula is not None:
            validation = DataValidation(type="list", formula1=formula, allow_blank=True, showErrorMessage=False)
            sheet.add_data_validation(validation)
            validation.add(cells)
        if column.kind == BOOL:
            # "Так" - зелена клітинка, "Ні" - сіра (умовне форматування: колір
            # міняється сам, коли користувач обирає інше значення).
            sheet.conditional_formatting.add(
                cells, CellIsRule(operator="equal", formula=[f'"{YES}"'], fill=_YES_FILL, font=Font(bold=True, color="2E6B24")),
            )
            sheet.conditional_formatting.add(
                cells, CellIsRule(operator="equal", formula=[f'"{NO}"'], fill=_NO_FILL, font=Font(color="8C8C8C")),
            )


def _cell_alignment(column):
    if column.center or column.kind in (BOOL, DATE, DAY, INT, COLOR):
        return _CENTER
    if column.wrap or column.kind in (LINES, LIST):
        return _WRAP
    # Номер чи пункт ліворуч, як і текст: 30 і NOT_PAID в одній колонці.
    return _LEFT if column.kind == NUMBER_TEXT else _TOP


_NO_BAND = object()


def _write_rows(sheet, first_row, columns, rows, band_by=None, empty_rows=_EMPTY_ROWS):
    """Рядки rows ({key: значення}) з first_row і empty_rows порожніх рядків з
    рамками під ними (видно, куди дописувати). Повертає номер останнього рядка.

    Оформлення рядка: "_style": "point" - рядок-заголовок блоку (помаранчевий,
    жирний), "muted" - приглушений; "_dim": ключі колонок, текст яких сірий
    (напр. повтор значення з рядка-заголовка). Чергування заливки: кожен
    рядок, або (band_by - ключ колонки) щоразу, коли змінюється значення цієї
    колонки (напр. група підстав)."""
    row_index, stripe, previous_band = first_row, True, _NO_BAND
    for row in rows:
        style = row.get("_style")
        dim = set(row.get("_dim", ()))
        if band_by is None:
            stripe = not stripe
        else:
            band_value = normalize_name(row.get(band_by) or "")
            if band_value != previous_band:
                stripe = previous_band is not _NO_BAND and not stripe
                previous_band = band_value
        height = None
        for start, column in zip(_starts(columns), columns):
            _merge_span(sheet, row_index, start, column)
            cell = sheet.cell(row=row_index, column=start)
            _set_cell(cell, row.get(column.key), column.kind)
            cell.alignment = _cell_alignment(column)
            if column.span > 1 and cell.value is not None and (column.wrap or column.kind in (LINES, LIST)):
                # Об'єднані клітинки Excel сам за висотою тексту не підганяє.
                height = max(height or 0, _text_height(cell_text(cell.value), column.width * 1.05))
            for index in range(start, start + column.span):
                part = sheet.cell(row=row_index, column=index)
                if style == "point":
                    part.fill, part.font, part.border = _POINT_FILL, _POINT_FONT, _POINT_BORDER
                    continue
                part.border = _BORDER
                if style == "muted":
                    part.fill, part.font = _MUTED_FILL, _MUTED_FONT
                elif stripe:
                    part.fill = _STRIPE_FILL
                if column.key in dim:
                    part.font = _DIM_FONT
            if column.kind == COLOR and style != "point":
                color = row.get(column.key)
                cell.fill = PatternFill("solid", start_color=color, end_color=color) if color else PatternFill(fill_type=None)
        if height:
            sheet.row_dimensions[row_index].height = height
        row_index += 1
    for _ in range(empty_rows):
        for start, column in zip(_starts(columns), columns):
            _merge_span(sheet, row_index, start, column)
            for index in range(start, start + column.span):
                sheet.cell(row=row_index, column=index).border = _BORDER
        row_index += 1
    return row_index - 1


def write_table(workbook, sheet_name, columns, rows, *, title=None, hint="", tab_color=None, band_by=None,
                frozen_columns=0):
    """Новий аркуш з однією таблицею: назва (title, типово - назва аркуша) й
    підказка над таблицею, кольорові групи колонок, заголовки (пояснення
    колонки - у примітці до заголовка) і рядки rows (оформлення - _write_rows).
    BOOL-колонки - випадний список "Так/Ні" і колір значення. Повертає аркуш."""
    sheet = _new_sheet(workbook, sheet_name, tab_color)
    _write_banner(sheet, title or sheet_name, hint, len(columns), sum(column.width for column in columns))
    _write_groups(sheet, columns)
    _write_header(sheet, columns)
    _set_widths(sheet, [columns])
    sheet.print_title_rows = f"{HEADER_ROW}:{HEADER_ROW}"
    _write_rows(sheet, FIRST_DATA_ROW, columns, rows, band_by)
    _add_validations(sheet, columns, FIRST_DATA_ROW, FIRST_DATA_ROW + _VALIDATION_ROWS)
    sheet.freeze_panes = sheet.cell(row=FIRST_DATA_ROW, column=frozen_columns + 1)
    return sheet


def _settings_columns(all_settings, label_width, value_width, note_width, wrap_values, spans=(1, 1, 1, 1)):
    # Технічні назви - дрібним шрифтом, тож на символ треба менше ширини.
    key_width = max(18, min(40, math.ceil(max((len(setting.key) for setting in all_settings), default=0) * 0.95) + 2))
    label_span, value_span, note_span, key_span = spans
    return (
        Column("label", LABEL_HEADER, width=label_width, span=label_span),
        Column("value", VALUE_HEADER, width=value_width, wrap=wrap_values, span=value_span),
        Column("note", NOTE_HEADER, width=note_width, wrap=True, span=note_span),
        Column("key", KEY_HEADER, width=key_width, span=key_span),
    )


def _all_settings(settings, values):
    """settings і параметри з values, яких у settings немає (тексти документів з
    довільним набором ключів), - наприкінці."""
    known = {setting.key for setting in settings}
    return (*settings, *(Setting(key, TEXT, False) for key in values if key not in known))


def _write_settings_rows(sheet, first_row, all_settings, values, wrap_values, columns=None):
    """Рядки параметрів "Назва | Значення | Пояснення | Параметр". Клітинки
    "Значення" підсвічені - саме їх редагують; "Параметр" - незмінна технічна
    назва (за нею програма шукає параметр). Повертає номер останнього рядка."""
    columns = columns or _settings_columns(all_settings, 34, 45, 58, wrap_values)
    starts = dict(zip((column.key for column in columns), _starts(columns)))
    row_index = first_row - 1
    for row_index, setting in enumerate(all_settings, start=first_row):
        for start, column in zip(_starts(columns), columns):
            _merge_span(sheet, row_index, start, column)
            for index in range(start, start + column.span):
                sheet.cell(row=row_index, column=index).border = _BORDER
        label_cell = sheet.cell(row=row_index, column=starts["label"], value=setting.label or setting.key)
        label_cell.font = _BOLD
        label_cell.alignment = _WRAP
        value_cell = sheet.cell(row=row_index, column=starts["value"])
        _set_cell(value_cell, values.get(setting.key), setting.kind)
        value_cell.alignment = _WRAP if wrap_values or setting.kind in (LINES, LIST) else _TOP
        if setting.kind == INT:
            value_cell.alignment = Alignment(horizontal="left", vertical="top")
        note_cell = sheet.cell(row=row_index, column=starts["note"])
        if setting.note:
            _set_text(note_cell, setting.note)
        note_cell.font = _NOTE_FONT
        note_cell.alignment = _WRAP
        key_cell = sheet.cell(row=row_index, column=starts["key"], value=setting.key)
        key_cell.font = _KEY_FONT
        key_cell.alignment = _TOP
        for key, fill in (("label", _LABEL_FILL), ("value", _EDIT_FILL)):
            column = next(column for column in columns if column.key == key)
            for index in range(starts[key], starts[key] + column.span):
                sheet.cell(row=row_index, column=index).fill = fill
        if any(column.span > 1 for column in columns):
            # Об'єднані клітинки Excel сам за висотою тексту не підганяє.
            texts = ((cell_text(values.get(setting.key)), columns[1].width), (setting.note or "", columns[2].width * 1.25),
                     (setting.label or setting.key, columns[0].width))
            sheet.row_dimensions[row_index].height = max(_text_height(text, width * 1.05) for text, width in texts)
    return row_index


def write_settings_sheet(workbook, sheet_name, settings, values, *, title=None, hint="", tab_color=None,
                         label_width=34, value_width=45, note_width=58, wrap_values=False):
    """Новий аркуш з однією таблицею параметрів "Назва | Значення | Пояснення |
    Параметр": по рядку на setting (і на параметри з values поза settings)."""
    all_settings = _all_settings(settings, values)
    columns = _settings_columns(all_settings, label_width, value_width, note_width, wrap_values)
    sheet = _new_sheet(workbook, sheet_name, tab_color)
    _write_banner(sheet, title or sheet_name, hint, len(columns), sum(column.width for column in columns))
    _write_groups(sheet, columns)
    _write_header(sheet, columns)
    _set_widths(sheet, [columns])
    _write_settings_rows(sheet, FIRST_DATA_ROW, all_settings, values, wrap_values, columns)
    sheet.freeze_panes = sheet.cell(row=FIRST_DATA_ROW, column=1)
    return sheet


@dataclass
class Section:
    """Таблиця на аркуші з кількома таблицями (write_sections).

    Звичайна таблиця - columns і rows (band_by - як у _write_rows); таблиця
    параметрів "Назва | Значення | Пояснення | Параметр" - settings і values
    (widths - ширини назви, значення й пояснення; spans - скільки колонок
    аркуша займає назва, значення, пояснення й параметр). paint(sheet, перший
    рядок даних, рядки) - додаткове оформлення проєкту (напр. колір у клітинці)."""
    name: str
    hint: str = ""
    columns: tuple = ()
    rows: list = ()
    band_by: str = None
    settings: tuple = None
    values: dict = None
    widths: tuple = (34, 45, 58)
    spans: tuple = (1, 1, 1, 1)
    wrap_values: bool = False
    paint: object = None


# Порожніх рядків з рамками під кожною таблицею аркуша з кількома таблицями -
# місце для нових записів (бракує - вставляють рядок усередині таблиці).
_SECTION_EMPTY_ROWS = 5


def write_sections(workbook, sheet_name, sections, *, title, hint="", tab_color=None, frozen_columns=0):
    """Новий аркуш з кількома таблицями одна під одною: зверху назва й
    підказка аркуша, далі кожна таблиця - кольорова смуга "■ назва" (за нею
    програма таблицю й знаходить, locate_table), підказка, заголовки, рядки й
    кілька порожніх рядків. Рядок смуги кожної таблиці запам'ятовується в
    книзі - на нього ведуть посилання аркуша "Інструкція". frozen_columns -
    скільки колонок зліва лишаються на місці, коли широкий аркуш гортають
    праворуч. Повертає аркуш."""
    sheet = _new_sheet(workbook, sheet_name, tab_color)
    band_fill = PatternFill("solid", start_color=tab_color or TAB_INFO)
    prepared = []
    for section in sections:
        if section.settings is not None:
            all_settings = _all_settings(section.settings, section.values or {})
            columns = _settings_columns(all_settings, *section.widths, section.wrap_values, section.spans)
            prepared.append((section, columns, all_settings))
        else:
            prepared.append((section, tuple(section.columns), None))
    widest = max((sum(column.width for column in columns) for _section, columns, _settings in prepared), default=0)
    most = max((_total_span(columns) for _section, columns, _settings in prepared), default=1)
    _write_banner(sheet, title, hint, most, widest)
    # Смуги й підказки всіх таблиць аркуша - однакової ширини, як і назва аркуша.
    span, width = _banner_columns(most, widest)
    sheet.row_dimensions[GROUP_ROW].height = 8
    _set_widths(sheet, [columns for _section, columns, _settings in prepared])
    registry = getattr(workbook, "_settings_sections", None)
    if registry is None:
        registry = {}
        workbook._settings_sections = registry
    row = GROUP_ROW + 1
    for section, columns, all_settings in prepared:
        _merged_text_row(sheet, row, section_band_text(section.name), span, width,
                         font=Font(bold=True, size=12, color="FFFFFF"), fill=band_fill, height=24)
        registry[(normalize_name(sheet_name), normalize_name(section.name))] = row
        row += 1
        if section.hint:
            _merged_text_row(sheet, row, section.hint, span, width, font=_HINT_FONT)
            row += 1
        if _write_groups(sheet, columns, row):
            row += 1
        _write_header(sheet, columns, row)
        first_data = row + 1
        if all_settings is not None:
            last = _write_settings_rows(sheet, first_data, all_settings, section.values or {}, section.wrap_values, columns)
        else:
            last = _write_rows(sheet, first_data, columns, section.rows, section.band_by, _SECTION_EMPTY_ROWS)
            _add_validations(sheet, columns, first_data, last)
            if section.paint is not None:
                section.paint(sheet, first_data, list(section.rows))
        row = last + 2
        sheet.row_dimensions[last + 1].height = 14
    if frozen_columns:
        sheet.freeze_panes = f"{get_column_letter(frozen_columns + 1)}1"
    return sheet


INSTRUCTIONS_SHEET = "Інструкція"
# Заголовок блоку "що де змінити" на аркуші "Інструкція".
TASKS_HEADING = "Що потрібно зробити - де це змінити"


def _link_target(workbook, sheet_name, section):
    row = getattr(workbook, "_settings_sections", {}).get((normalize_name(sheet_name), normalize_name(section or "")), 1)
    return f"'{sheet_name}'!A{row}"


def _heading_row(sheet, row_index, heading, color, width_count):
    sheet.merge_cells(start_row=row_index, start_column=1, end_row=row_index, end_column=width_count)
    heading_cell = sheet.cell(row=row_index, column=1, value=heading)
    heading_cell.font = _GROUP_FONT
    heading_cell.alignment = Alignment(vertical="center", indent=1)
    for column in range(1, width_count + 1):
        sheet.cell(row=row_index, column=column).fill = PatternFill("solid", start_color=color)
    sheet.row_dimensions[row_index].height = 22


def write_instructions(workbook, title, intro, tasks=(), contents=(), tips=()):
    """Перший аркуш "Інструкція" (код його не читає): вступ; "Що потрібно
    зробити - де це змінити" - tasks = [(що зробити, [(аркуш, таблиця чи None),
    ...]), ...]; "Що де лежить" - contents = [(аркуш, колір, [(таблиця чи None,
    що там), ...]), ...]; поради наприкінці. Назва таблиці - посилання прямо на
    її смугу на аркуші."""
    sheet = _new_sheet(workbook, INSTRUCTIONS_SHEET, TAB_INFO, index=0)
    widths = (34, 96)
    for index, width in enumerate(widths, start=1):
        sheet.column_dimensions[get_column_letter(index)].width = width
    _write_banner(sheet, title, intro, len(widths), sum(widths))
    row_index = HEADER_ROW

    def item_row(places, description):
        nonlocal row_index
        link = sheet.cell(row=row_index, column=1)
        _set_text(link, " / ".join(f"{sheet_name} > {section}" if section else sheet_name for sheet_name, section in places))
        target_sheet, target_section = places[0]
        link.hyperlink = Hyperlink(ref=link.coordinate, location=_link_target(workbook, target_sheet, target_section),
                                   display=link.value)
        link.font = _LINK_FONT
        link.alignment = _WRAP
        text = sheet.cell(row=row_index, column=2)
        _set_text(text, description)
        text.alignment = _WRAP
        for column in range(1, len(widths) + 1):
            sheet.cell(row=row_index, column=column).border = _BORDER
        sheet.row_dimensions[row_index].height = max(
            _text_height(description, widths[1] * 0.9), _text_height(link.value, widths[0] * 0.85),
        )
        row_index += 1

    if tasks:
        _heading_row(sheet, row_index, TASKS_HEADING, TAB_INFO, len(widths))
        row_index += 1
        for description, places in tasks:
            item_row(list(places), description)
        row_index += 1
    for sheet_name, color, items in contents:
        _heading_row(sheet, row_index, f"Аркуш «{sheet_name}»", color, len(widths))
        row_index += 1
        for section, description in items:
            item_row([(sheet_name, section)], description)
        row_index += 1
    for tip in tips:
        sheet.merge_cells(start_row=row_index, start_column=1, end_row=row_index, end_column=len(widths))
        tip_cell = sheet.cell(row=row_index, column=1)
        _set_text(tip_cell, tip)
        tip_cell.alignment = Alignment(wrap_text=True, vertical="top", indent=1)
        tip_cell.font = _HINT_FONT
        sheet.row_dimensions[row_index].height = _text_height(tip, sum(widths) * 1.0, line_height=14)
        row_index += 1
    workbook.active = 0
    for other in workbook.worksheets[1:]:
        other.sheet_view.tabSelected = False
    return sheet


def save_workbook(workbook, path):
    """Зберігає книгу через тимчасовий файл у тій самій теці й os.replace:
    якщо запис зірветься, наявний файл лишиться цілим. Файл відкритий в Excel
    (Windows не дає його замінити) - SettingsError з проханням закрити його."""
    os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
    save_checked(workbook, path, lambda _saved_path: True)


def free_backup_path(path, label="до оновлення"):
    """Шлях для копії книги path перед тим, як програма її перепише:
    "НАЛАШТУВАННЯ (до оновлення).xlsx", а якщо така копія вже є (від
    попереднього оновлення) - "НАЛАШТУВАННЯ (до оновлення 2).xlsx" і т. д.:
    наявну копію ніколи не перезаписуємо."""
    stem, extension = os.path.splitext(path)
    candidate, number = f"{stem} ({label}){extension}", 1
    while os.path.exists(candidate):
        number += 1
        candidate = f"{stem} ({label} {number}){extension}"
    return candidate


def load_editable(path):
    """Книга для зміни й повторного збереження. Відкривається через власний
    дескриптор файлу: openpyxl, якому дали шлях, тримає файл відкритим до
    збирання сміття, і Windows тоді не дає save_workbook його замінити."""
    try:
        with open(path, "rb") as handle:
            workbook = load_workbook(handle)
    except PermissionError as error:
        raise SettingsError(f"Не вдалося відкрити {path}: файл зайнятий іншою програмою.") from error
    # Розміру приміток openpyxl не читає й записав би їх маленькими (пояснення
    # колонки видно лише частково) - розмір той, з яким їх пише програма.
    for sheet in workbook.worksheets:
        for cell in list(sheet._cells.values()):
            if cell.comment is not None:
                cell.comment.width, cell.comment.height = _NOTE_WIDTH, _NOTE_HEIGHT
    return workbook


def update_table_cells(path, sheet_name, key_column, columns, updates):
    """Записує значення в наявні рядки аркуша-таблиці книги path, не чіпаючи
    решти книги (оформлення, примітки, інші аркуші).

    key_column - колонка, за значенням якої шукається рядок; updates -
    {значення key_column: {key колонки з columns: нове значення}}. Повертає
    множину ключів updates, для яких рядка не знайшлося (їх не записано)."""
    workbook = load_editable(path)
    sheet = _require_sheet(workbook, sheet_name)
    header_row, positions = _find_header(sheet, sheet_name, (key_column, *columns))
    kinds = {column.key: column.kind for column in columns}
    missing = set(updates)
    for row_number in range(header_row + 1, sheet.max_row + 1):
        raw_key = sheet.cell(row=row_number, column=positions[key_column.key] + 1).value
        if is_blank(raw_key):
            continue
        key = parse_value(raw_key, key_column.kind, location(sheet_name, row_number, key_column.header))
        if key not in updates:
            continue
        missing.discard(key)
        for field, value in updates[key].items():
            if field not in positions:
                continue
            cell = sheet.cell(row=row_number, column=positions[field] + 1)
            cell.value = None
            _set_cell(cell, value, kinds[field])
    save_workbook(workbook, path)
    return missing


# ---------------------------------------------------------------- зміна книги на місці

# Книгу, записану попередньою версією програми, оновлюють на місці, а не
# переписують: змінюються лише застарілі таблиці й рядки, решта книги
# (оформлення, примітки, власні колонки й таблиці користувача) лишається як
# була, і копія "(до оновлення)" не потрібна. Функції нижче змінюють книгу,
# відкриту load_editable; зберігає її save_checked.


@dataclass
class TableArea:
    """Таблиця наявної книги (find_area). band_row - рядок смуги "■ назва"
    (None - аркуш без смуг); columns і positions - знайдені колонки ({key:
    Column} і {key: номер колонки аркуша, 1 - A}); width - остання колонка
    рядка заголовків; рядки таблиці - first_row..last_row (останній рядок зі
    значенням чи рамкою, з порожніми рядками для нових записів), end_row -
    останній рядок до наступної смуги (followed) чи кінця аркуша."""
    sheet: object
    band_row: int
    header_row: int
    columns: dict
    positions: dict
    width: int
    first_row: int
    last_row: int
    end_row: int
    followed: bool

    def rows(self):
        return range(self.first_row, self.last_row + 1)

    def text(self, row, key):
        """Текст клітинки колонки key у рядку row ("" - колонки в таблиці немає)."""
        if key not in self.positions:
            return ""
        return cell_text(self.sheet.cell(row=row, column=self.positions[key]).value)


def _has_border(cell):
    border = cell.border
    return any(getattr(border, side).style for side in ("left", "right", "top", "bottom"))


def find_area(workbook, sheet_name, section, columns):
    """TableArea таблиці "■ section" аркуша sheet_name з колонками columns або
    None, якщо такої таблиці (чи її обов'язкових колонок) немає."""
    located = locate_table(workbook, sheet_name, section)
    if located is None:
        return None
    sheet, label, first, last = located
    end = last if last is not None else sheet.max_row
    try:
        header_row, positions = _find_header(sheet, label, columns, first, end)
    except SettingsError:
        return None
    band_row = first - 1 if first > 1 and _band_name(sheet.cell(row=first - 1, column=1).value) is not None else None
    width = max((cell.column for cell in sheet[header_row] if not is_blank(cell.value)), default=1)
    used = [row for row in range(header_row + 1, end + 1)
            if any(not is_blank(cell.value) or _has_border(cell)
                   for cell in (sheet.cell(row=row, column=column) for column in range(1, width + 1)))]
    return TableArea(
        sheet, band_row, header_row, {column.key: column for column in columns if column.key in positions},
        {key: index + 1 for key, index in positions.items()}, width, header_row + 1, max(used, default=header_row), end,
        last is not None,
    )


def _merged_in(sheet, first_row, last_row, first_column=1, last_column=None):
    """Чи перетинають об'єднані клітинки рядки first_row..last_row (і колонки)."""
    for merged in sheet.merged_cells.ranges:
        if merged.max_row < first_row or merged.min_row > last_row:
            continue
        if merged.max_col < first_column or (last_column is not None and merged.min_col > last_column):
            continue
        return True
    return False


def _row_copy(sheet, row, width):
    """Знімок рядка row (колонки 1..width): значення, оформлення, посилання,
    примітки й висота - для _paste_row."""
    cells = []
    for column in range(1, width + 1):
        cell = sheet.cell(row=row, column=column)
        cells.append((cell._value, cell.data_type, copy(cell._style),
                      copy(cell.hyperlink) if cell.hyperlink else None, copy(cell.comment) if cell.comment else None))
    return cells, sheet.row_dimensions[row].height


def _is_blank_copy(row_copy):
    return all(is_blank(value) for value, *_rest in row_copy[0])


def _paste_row(sheet, row, row_copy):
    cells, height = row_copy
    for column, (value, data_type, style, hyperlink, comment) in enumerate(cells, start=1):
        cell = sheet.cell(row=row, column=column)
        cell._value, cell.data_type = value, data_type
        cell._style = copy(style)
        cell.hyperlink = copy(hyperlink) if hyperlink else None
        cell.comment = copy(comment) if comment else None
    sheet.row_dimensions[row].height = height


def _reset_cell(cell):
    """Клітинка без значення, оформлення, посилання й примітки."""
    cell._value, cell.data_type = None, "n"
    cell._style = StyleArray()
    cell.hyperlink = None
    cell.comment = None


def rebuild_rows(area, layout):
    """Переставляє рядки таблиці area на місці. layout - [(рядок-джерело,
    {key колонки: нове значення}), ...] згори донизу: рядок, якого в layout
    немає, зникає, а той самий рядок можна взяти кілька разів (напр. замість
    одного рядка - два). Рядок копіюється цілим - з оформленням, об'єднаними
    в межах рядка клітинками (напр. "Пояснення" таблиці параметрів) і власними
    колонками користувача праворуч; рядки, що лишились у кінці таблиці,
    стають порожніми (як порожній рядок таблиці, а немає такого - без
    оформлення). Повертає False (книга не змінюється), якщо рядків у layout
    більше, ніж вміщає таблиця з її порожніми рядками, чи в таблиці є
    клітинки, об'єднані на кілька рядків."""
    sheet = area.sheet
    capacity = area.last_row - area.first_row + 1
    width = max(sheet.max_column, area.width)
    layout = list(layout)
    merged = [cells for cells in sheet.merged_cells.ranges
              if cells.max_row >= area.first_row and cells.min_row <= area.last_row]
    if any(cells.min_row != cells.max_row or not area.first_row <= cells.min_row <= area.last_row for cells in merged):
        return False
    spans = {row: [(cells.min_col, cells.max_col) for cells in merged if cells.min_row == row] for row in area.rows()}
    copies = {row: _row_copy(sheet, row, width) for row in area.rows()}
    # Нові рядки займають порожні рядки внизу таблиці.
    while len(layout) > capacity and not layout[-1][1] and _is_blank_copy(copies[layout[-1][0]]):
        layout.pop()
    if len(layout) > capacity:
        return False
    for cells in merged:
        sheet.unmerge_cells(cells.coord)
    spare_row = next((row for row in reversed(area.rows()) if _is_blank_copy(copies[row])), None)
    for offset, row in enumerate(area.rows()):
        source = layout[offset][0] if offset < len(layout) else spare_row
        if source is None:
            for column in range(1, width + 1):
                _reset_cell(sheet.cell(row=row, column=column))
            sheet.row_dimensions[row].height = None
            continue
        _paste_row(sheet, row, copies[source])
        for first, last in spans[source]:
            sheet.merge_cells(start_row=row, start_column=first, end_row=row, end_column=last)
        if offset < len(layout):
            set_cells(area, row, layout[offset][1])
    return True


def set_cells(area, row, values):
    """Записує values ({key колонки: значення}) у рядок row таблиці area
    (колонки, якої в таблиці немає, - пропускає)."""
    for key, value in values.items():
        if key not in area.positions:
            continue
        cell = area.sheet.cell(row=row, column=area.positions[key])
        cell.value = None
        _set_cell(cell, value, area.columns[key].kind)


def append_row(area, values):
    """Дописує рядок values ({key колонки: значення}) одразу під таблицею area,
    з оформленням її останнього рядка (рамки, заливка, об'єднані клітинки).
    Висоту, якщо в того рядка вона задана (об'єднані клітинки Excel сам не
    підганяє), - за новим текстом. Повертає False (нічого не змінено), якщо
    місця немає: рядок під таблицею зайнятий чи до наступної таблиці не
    лишилось би порожнього рядка."""
    sheet, row = area.sheet, area.last_row + 1
    width = max(sheet.max_column, area.width)
    if (area.followed and row >= area.end_row) or _merged_in(sheet, row, row) or any(
            not is_blank(sheet.cell(row=row, column=column).value) for column in range(1, width + 1)):
        return False
    for column in range(1, width + 1):
        sheet.cell(row=row, column=column)._style = copy(sheet.cell(row=area.last_row, column=column)._style)
    merged = [cells for cells in sheet.merged_cells.ranges if cells.min_row == cells.max_row == area.last_row]
    for cells in merged:
        sheet.merge_cells(start_row=row, start_column=cells.min_col, end_row=row, end_column=cells.max_col)
    fixed_height = sheet.row_dimensions[area.last_row].height is not None
    area.last_row = row
    set_cells(area, row, values)
    if fixed_height:
        _fit_row_height(area, row, values)
    return True


def _fit_row_height(area, row, keys):
    """Висота рядка row - за текстом його колонок keys: об'єднані клітинки
    Excel сам не підганяє."""
    sheet = area.sheet
    spans = {cells.min_col: cells.max_col for cells in sheet.merged_cells.ranges if cells.min_row == cells.max_row == row}
    heights = []
    for key in keys:
        if key not in area.positions:
            continue
        column = area.positions[key]
        cell = sheet.cell(row=row, column=column)
        # Дрібний шрифт (пояснення) вміщає в рядок більше літер - як у _write_settings_rows.
        scale = 1.25 if (cell.font.sz or 11) <= 10 else 1.0
        chars = sum(_column_width(sheet, index) for index in range(column, spans.get(column, column) + 1)) * scale
        heights.append(_text_height(cell_text(cell.value), chars * 1.05))
    sheet.row_dimensions[row].height = max(heights, default=None)


def set_row_text(area, row, key, text):
    """Текст клітинки колонки key у рядку row таблиці area - text; висота рядка,
    якщо вона задана, - під нього."""
    _set_text(area.sheet.cell(row=row, column=area.positions[key]), text)
    if area.sheet.row_dimensions[row].height is not None:
        _fit_row_height(area, row, area.positions)


def rename_band(area, old_name, new_name):
    """Смуга таблиці area "■ old_name" стає "■ new_name"; дописане
    користувачем пояснення після назви лишається."""
    cell = area.sheet.cell(row=area.band_row, column=1)
    text = str(cell.value).strip()[len(SECTION_MARK):].strip()
    suffix = text[len(old_name):] if normalize_name(text[:len(old_name)]) == normalize_name(old_name) else ""
    _set_text(cell, section_band_text(new_name) + suffix)


def rename_header(area, key):
    """Заголовок колонки key таблиці area під колишньою назвою (Column.aliases)
    стає теперішнім (вигляд клітинки той самий). Повертає, чи щось змінено."""
    column = area.columns[key]
    cell = area.sheet.cell(row=area.header_row, column=area.positions[key])
    if _normalize_header(cell.value) == _normalize_header(column.header):
        return False
    cell.value = column.header
    return True


def _column_width(sheet, column):
    dimension = sheet.column_dimensions.get(get_column_letter(column))
    return dimension.width if dimension is not None and dimension.width else _DEFAULT_COLUMN_WIDTH


def set_hint(area, hint):
    """Підказка під смугою таблиці area - hint (висота рядка - під новий
    текст). Рядка підказки немає чи вона вже така - нічого не змінюється.
    Повертає, чи щось змінено."""
    sheet, row = area.sheet, (area.band_row or 0) + 1
    if area.band_row is None or row >= area.header_row or is_blank(sheet.cell(row=row, column=1).value):
        return False
    if cell_text(sheet.cell(row=row, column=1).value) == cell_text(hint):
        return False
    _set_text(sheet.cell(row=row, column=1), hint)
    merged = next((cells for cells in sheet.merged_cells.ranges if cells.min_row == row and cells.min_col == 1), None)
    width = sum(_column_width(sheet, column) for column in range(1, (merged.max_col if merged else 1) + 1))
    sheet.row_dimensions[row].height = _text_height(hint, width * 1.05, line_height=14)
    return True


def _drop_rules(sheet, column, first_row, last_row):
    """Прибирає випадні списки й умовне форматування клітинок колонки column
    у рядках first_row..last_row (решта діапазонів тих самих правил лишається)."""
    def inside(cells):
        return cells.min_col == cells.max_col == column and first_row <= cells.min_row and cells.max_row <= last_row

    for validation in list(sheet.data_validations.dataValidation):
        kept = [cells for cells in validation.sqref.ranges if not inside(cells)]
        if len(kept) == len(validation.sqref.ranges):
            continue
        if kept:
            validation.sqref = MultiCellRange(kept)
        else:
            sheet.data_validations.dataValidation.remove(validation)
    formatting = sheet.conditional_formatting
    for rules_range in list(formatting):
        kept = [cells for cells in rules_range.sqref.ranges if not inside(cells)]
        if len(kept) == len(rules_range.sqref.ranges):
            continue
        rules = formatting._cf_rules.pop(rules_range)
        if kept:
            formatting._cf_rules[ConditionalFormatting(sqref=MultiCellRange(kept))] = rules


def drop_columns(area, keys):
    """Прибирає колонки keys таблиці area: заголовок з приміткою, значення й
    оформлення клітинок, випадні списки й умовне форматування. Повертає False
    (нічого не змінено), якщо в цих колонках є об'єднані клітинки."""
    sheet = area.sheet
    columns = [area.positions[key] for key in keys]
    if any(_merged_in(sheet, area.header_row, area.last_row, column, column) for column in columns):
        return False
    for key, column in zip(keys, columns):
        for row in range(area.header_row, area.last_row + 1):
            _reset_cell(sheet.cell(row=row, column=column))
        _drop_rules(sheet, column, area.first_row, area.end_row)
        del area.positions[key]
        area.columns.pop(key, None)
    return True


def add_column(area, column):
    """Дописує колонку column праворуч таблиці area: заголовок з приміткою, а
    клітинки - з рамками й заливкою сусідньої колонки ліворуч. Повертає False
    (нічого не змінено), якщо там уже щось є (власна колонка користувача) чи
    об'єднані клітинки."""
    sheet, target = area.sheet, area.width + 1
    rows = range(area.header_row, area.last_row + 1)
    if _merged_in(sheet, area.header_row, area.last_row, target - 1, target) or any(
            not is_blank(sheet.cell(row=row, column=target).value) for row in rows):
        return False
    for row in rows:
        sheet.cell(row=row, column=target)._style = copy(sheet.cell(row=row, column=target - 1)._style)
    header = sheet.cell(row=area.header_row, column=target)
    _set_text(header, column.header)
    header.comment = _note(column.note) if column.note else None
    for row in area.rows():
        sheet.cell(row=row, column=target).alignment = _cell_alignment(column)
    if _column_width(sheet, target) < column.width:
        sheet.column_dimensions[get_column_letter(target)].width = column.width
    area.positions[column.key], area.columns[column.key], area.width = target, column, target
    return True


def set_choices(area, key):
    """Випадний список колонки key таблиці area - з теперішніми варіантами
    (area.columns[key].choices), а примітка заголовка - теперішня примітка
    колонки (напр. нова книга addons у списку "Звірка"). Список цієї колонки
    переписується на місці (ті самі клітинки); немає жодного - з'являється на
    рядки таблиці. Повертає, чи щось змінено (False - уже такі, чи варіанти не
    вміщаються в список Excel)."""
    column = area.columns[key]
    formula = _list_formula(column.choices) if column.choices else None
    if formula is None:
        return False
    sheet, index = area.sheet, area.positions[key]

    def inside(cells):
        return cells.min_col == cells.max_col == index and area.first_row <= cells.min_row and cells.max_row <= area.end_row

    changed, found = False, False
    for validation in sheet.data_validations.dataValidation:
        if validation.type != "list" or not all(inside(cells) for cells in validation.sqref.ranges):
            continue
        found = True
        if validation.formula1 != formula:
            validation.formula1 = formula
            changed = True
    if not found:
        letter = get_column_letter(index)
        validation = DataValidation(type="list", formula1=formula, allow_blank=True, showErrorMessage=False)
        sheet.add_data_validation(validation)
        validation.add(f"{letter}{area.first_row}:{letter}{max(area.last_row, area.first_row)}")
        changed = True
    return set_note(area, key) or changed


def set_note(area, key):
    """Примітка до заголовка колонки key таблиці area - теперішня примітка
    колонки (Column.note). Повертає, чи щось змінено."""
    column = area.columns[key]
    header = area.sheet.cell(row=area.header_row, column=area.positions[key])
    if not column.note or (header.comment is not None and header.comment.text == column.note):
        return False
    header.comment = _note(column.note)
    return True


def band_rows(workbook, tables):
    """Рядки смуг таблиць tables ([(аркуш, таблиця), ...]) - для посилань
    аркуша "Інструкція" (write_instructions), коли його пишуть у наявну книгу."""
    rows = {}
    for sheet_name, section in tables:
        sheet = find_sheet(workbook, sheet_name)
        row = _band_row(_bands(sheet), normalize_name(section)) if sheet is not None and section else None
        if row is not None:
            rows[(normalize_name(sheet_name), normalize_name(section))] = row
    return rows


def save_checked(workbook, path, check):
    """Зберігає змінену книгу на місце path, лише якщо check(шлях до
    збереженої копії) - True: копія пишеться поруч, перевіряється й тоді
    замінює книгу (os.replace), інакше видаляється. Повертає, чи замінено
    книгу. Файл відкритий в Excel - SettingsError з проханням закрити його."""
    directory = os.path.dirname(os.path.abspath(path))
    handle, temp_path = tempfile.mkstemp(prefix=".~", suffix=".xlsx", dir=directory)
    os.close(handle)
    try:
        workbook.save(temp_path)
        if not check(temp_path):
            return False
        os.replace(temp_path, path)
        return True
    except PermissionError as error:
        raise SettingsError(
            f"Не вдалося записати {path}: файл відкритий в Excel чи іншій програмі. Закрийте його й спробуйте ще раз."
        ) from error
    finally:
        if os.path.exists(temp_path):
            os.remove(temp_path)
