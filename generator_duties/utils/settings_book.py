"""Книга налаштувань resources/НАЛАШТУВАННЯ.xlsx (замість колишнього data.json).

Модуль лише цього проєкту (generator_duties) - спільних модулів з іншими
проєктами немає; вигляд книги такий самий, як у generator_timesheet, щоб
користувачу було звично.

Аркуші:
- «Загальні» - параметр на рядок: Назва | Значення | Пояснення | Параметр.
  Рядки шукаються за колонкою «Параметр», тож порядок рядків довільний.
  Порожніх клітинок у книзі немає: «типову поведінку» позначає слово
  («авто», «найновіший», «зі штату», «не вказувати», «усі рядки»);
- «Назви посад» - повні назви посад, яких бракує в штаті (рядок є, код ВОС
  є, а колонка повної назви порожня): Індекс посади | Посада в штаті |
  Повна назва посади.

load_settings повертає словник тієї самої будови, що й колишній data.json
(unit, roster, signer, duplex, blank_rows) + approver, lantern,
statute_without_navy і roster.position_names ({індекс посади: повна назва}) -
решта програми книги не знає."""
import json
import os
import re
from dataclasses import dataclass
from datetime import date

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation

from content.docx_text import clean_text

SHEET_GENERAL = "Загальні"
SHEET_POSITION_NAMES = "Назви посад"

# Слова "типової поведінки" - замість порожньої клітинки.
AUTO = "авто"
NEWEST = "найновіший"
ALL_ROWS = "усі рядки"
FROM_ROSTER = "зі штату"
OMIT = "не вказувати"
YES = "Так"
NO = "Ні"

TEXT = "text"
LINES = "lines"  # кілька значень - кожне з нового рядка клітинки (Alt+Enter)
BOOL = "bool"
INT = "int"

HEADER_NAME = "Назва"
HEADER_VALUE = "Значення"
HEADER_NOTE = "Пояснення"
HEADER_KEY = "Параметр"
HEADER_INDEX = "Індекс посади"
HEADER_SHORT = "Посада в штаті"
HEADER_FULL = "Повна назва посади"

_TITLE_FILL = PatternFill("solid", start_color="1F3864")
_SECTION_FILL = PatternFill("solid", start_color="2F5597")
_HEADER_FILL = PatternFill("solid", start_color="D9E2F3")
_LABEL_FILL = PatternFill("solid", start_color="EEF3FA")
_EDIT_FILL = PatternFill("solid", start_color="FFF8E1")
_THIN = Side(style="thin", color="C9D1DC")
_BORDER = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_HEADER_BORDER = Border(left=_THIN, right=_THIN, top=_THIN, bottom=Side(style="medium", color="2F5597"))
_TITLE_FONT = Font(bold=True, size=14, color="FFFFFF")
_SECTION_FONT = Font(bold=True, size=12, color="FFFFFF")
_HINT_FONT = Font(italic=True, size=10, color="595959")
_HEADER_FONT = Font(bold=True, color="1F3864")
_BOLD = Font(bold=True)
_NOTE_FONT = Font(italic=True, size=10, color="595959")
_KEY_FONT = Font(size=9, color="8C8C8C")
_WRAP = Alignment(wrap_text=True, vertical="top")
_HEADER_ALIGN = Alignment(horizontal="center", vertical="center", wrap_text=True)

_HEADER_SEARCH_ROWS = 10
_TRUE_WORDS = {"так", "т", "true", "yes", "1", "+"}
_FALSE_WORDS = {"ні", "н", "false", "no", "0", "-"}
_LINES_RE = re.compile(r"[\n;]")


class SettingsError(ValueError):
    """Помилка в книзі налаштувань - текст для користувача: де саме й що не так."""


@dataclass(frozen=True)
class Parameter:
    key: str  # шлях у словнику налаштувань: "unit.MILITARY_UNIT"
    label: str
    note: str
    kind: str = TEXT
    # Слово типової поведінки (значення "не задано"); для BOOL - немає.
    special: str = ""


SECTIONS = (
    ("Підрозділ (титульний аркуш, підписи, Положення)", (
        Parameter("unit.MILITARY_UNIT", "Військова частина",
                  "Перший рядок титульного аркуша книг, напр. «Військова частина А0000». "
                  f"«{AUTO}» - з назв посад у штаті.", special=AUTO),
        Parameter("unit.MILITARY_UNIT_GENITIVE", "Військова частина (родовий відмінок)",
                  "Під назвою книги, у підписі комбата і в чернетці Положення, напр. «військової частини А0000». "
                  f"«{AUTO}» - з назв посад у штаті.", special=AUTO),
        Parameter("unit.BATTALION_GENITIVE", "Батальйон (родовий відмінок)",
                  "Під назвою книги і в чернетці Положення, напр. «0 батальйону». "
                  f"«{AUTO}» - з назв посад у штаті.", special=AUTO),
        Parameter("unit.SETTLEMENT", "Населений пункт (місто)",
                  "Унизу обох титульних аркушів, над роком - як писати: напр. «н.п. Н.П.1», для міста - "
                  f"«м. Н.П.1». «{OMIT}» - лише рік.", special=OMIT),
    )),
    ("Штат", (
        Parameter("roster.file", "Файл штату",
                  f"Назва файлу в resources/. «{NEWEST}» - найновіший .xlsx/.xlsm у resources/ "
                  "(крім Обов'язки*.xlsx і цієї книги).", special=NEWEST),
        Parameter("roster.sheet", "Аркуш штату",
                  f"Назва аркуша. «{AUTO}» - перший аркуш, де є колонки «Посада» і «ПІБ».", special=AUTO),
        Parameter("roster.include_if_contains", "Брати лише рядки, що містять",
                  "Лише посади, у підрозділі чи назві яких є цей текст (кілька - кожен з нового рядка, "
                  f"Alt+Enter). «{ALL_ROWS}» - без відбору.", kind=LINES, special=ALL_ROWS),
        Parameter("roster.position_suffixes", "Прибирати з назв посад",
                  "Ланцюг вищого підрозділу, якого не має бути в назві посади в книгах (кілька - кожен з нового "
                  f"рядка, Alt+Enter). «{AUTO}» - спільне закінчення назв посад і підрозділів штату.",
                  kind=LINES, special=AUTO),
    )),
    ("Підписант (комбат)", (
        Parameter("signer.position", "Посада",
                  f"Посада під підписом. «{FROM_ROSTER}» - «Командир батальйону» зі штату + військова частина.",
                  special=FROM_ROSTER),
        Parameter("signer.rank", "Військове звання",
                  f"«{FROM_ROSTER}» - фактичне звання комбата. Впишіть інше, якщо підписує ТВО.", special=FROM_ROSTER),
        Parameter("signer.name", "Ім'я ПРІЗВИЩЕ",
                  f"«{FROM_ROSTER}» - з ПІБ комбата у штаті. Впишіть інше, якщо підписує ТВО.", special=FROM_ROSTER),
    )),
    ("Затвердження (титульний аркуш)", (
        Parameter("approver.position", "Посада",
                  "Рядок під «ЗАТВЕРДЖУЮ» на другому титульному аркуші, напр. «Командир військової частини "
                  f"А0000». «{OMIT}» (і звання, й ім'я) - лише обкладинка, без титулу із «ЗАТВЕРДЖУЮ».",
                  special=OMIT),
        Parameter("approver.rank", "Військове звання", f"Напр. «підполковник». «{OMIT}» - без звання.", special=OMIT),
        Parameter("approver.name", "Ім'я ПРІЗВИЩЕ", f"Напр. «Перший ПЕРШИЙ». «{OMIT}» - без імені.", special=OMIT),
        Parameter("approver.date", "Дата",
                  f"Рядок дати під підписом, напр. «__.01.2027». «{AUTO}» - «__.__.202_»: рік книги без останньої "
                  "цифри, її вписують від руки.", special=AUTO),
    )),
    ("Ліхтарик (останній аркуш)", (
        Parameter("lantern.copies", "Кількість примірників",
                  "Перший рядок ліхтарика - унизу останнього аркуша книги. Усі клітинки цього розділу - рядки "
                  f"ліхтарика, як вони мають бути в книзі; «{OMIT}» - такого рядка немає.", special=OMIT),
        Parameter("lantern.copy_1", "Примірник № 1", f"Напр. «Прим. № 1: 0 бат». «{OMIT}» - рядка немає.", special=OMIT),
        Parameter("lantern.copy_2", "Примірник № 2", f"Напр. «Прим. № 2: 00 обр, у справу». «{OMIT}» - рядка немає.",
                  special=OMIT),
        Parameter("lantern.clause", "Пункт ПСІ", f"Напр. «Пункт 1.2 ПСІ ЗСУ-2025». «{OMIT}» - рядка немає.",
                  special=OMIT),
        Parameter("lantern.executed", "Хто виконав і надрукував",
                  f"Рядок перед посадою виконавця. «{OMIT}» - рядка немає.", special=OMIT),
        Parameter("lantern.position", "Посада виконавця",
                  f"Напр. «Начальник групи планування 0 бат 00 обр». «{OMIT}» - рядка немає.", special=OMIT),
        Parameter("lantern.person", "Звання й ім'я виконавця",
                  f"Напр. «лейтенант Перший ПЕРШИЙ». «{OMIT}» - рядка немає.", special=OMIT),
        Parameter("lantern.workstation", "АРМ", f"Напр. «Виконано на АРМ № 1». «{OMIT}» - рядка немає.", special=OMIT),
        Parameter("lantern.date", "Дата", f"Напр. «02.12.2026». «{AUTO}» - день, коли створено книгу.", special=AUTO),
    )),
    ("Книги", (
        Parameter("duplex", "Двосторонній друк",
                  f"«{YES}» - аркушів (програма пише їх кількість після генерації) удвічі менше, ніж сторінок.",
                  kind=BOOL),
        Parameter("blank_rows", "Порожніх рядків у листі ознайомлення",
                  f"Для нових військовослужбовців. «{AUTO}» - 10% кількості посад (до десятків угору), не менше 20.",
                  kind=INT, special=AUTO),
    )),
    ("Статут внутрішньої служби", (
        Parameter("statute_without_navy", "Прибирати з тексту Статуту корабель і ранги",
                  f"«{YES}» - у витягу зі Статуту й в обов'язках, які програма бере зі Статуту, немає вставок для "
                  "кораблів: «роти (корабля)», «(на кораблі - …)», «(корабля 3 рангу)», «капітани 3 рангу», "
                  f"«контр-адмірали». «{NO}» - Статут дослівно.", kind=BOOL),
    )),
)
PARAMETERS = tuple(parameter for _, parameters in SECTIONS for parameter in parameters)

_GENERAL_HINT = ("Жовті клітинки - значення, решту не змінюйте. Кожне значення заповнене: слово «авто», "
                 "«найновіший», «зі штату», «не вказувати» чи «усі рядки» означає, що програма визначить "
                 "його сама.")
_NAMES_HINT = ("Посади, у рядках яких у штаті немає повної назви (є лише коротка й код ВОС) - без повної назви "
               "програма їх пропускає. Програма сама дописує сюди такі рядки; впишіть повну назву, як у "
               "сусідніх посадах штату (з підрозділом, батальйоном і військовою частиною).")


def default_settings():
    """Налаштування без книги й без data.json - усе визначає програма."""
    return {
        "unit": {"MILITARY_UNIT": "", "MILITARY_UNIT_GENITIVE": "", "BATTALION_GENITIVE": "", "SETTLEMENT": ""},
        "roster": {"file": "", "sheet": "", "include_if_contains": [], "position_suffixes": [], "position_names": {}},
        "signer": {"position": "", "rank": "", "name": ""},
        "approver": {"position": "", "rank": "", "name": "", "date": ""},
        "lantern": {
            "copies": "Надруковано в двох примірниках",
            "copy_1": "Прим. № 1: ____________",
            "copy_2": "",
            "clause": "Пункт 1.2 ПСІ ЗСУ-2025",
            "executed": "Виконано та надруковано гриф обмеження доступу надав:",
            "position": "____________",
            "person": "____________",
            "workstation": "Виконано на АРМ № ____",
            "date": "",
        },
        "duplex": False,
        "blank_rows": None,
        "statute_without_navy": True,
    }


def _get(data, key):
    value = data
    for part in key.split("."):
        value = value.get(part) if isinstance(value, dict) else None
    return value


def _set(data, key, value):
    *parents, last = key.split(".")
    for part in parents:
        data = data.setdefault(part, {})
    data[last] = value


def _to_cell(parameter, value):
    """Значення налаштування → текст клітинки (порожнє → слово типової поведінки)."""
    if parameter.kind == BOOL:
        return YES if value else NO
    if parameter.kind == INT:
        valid = isinstance(value, int) and not isinstance(value, bool) and value >= 0
        return value if valid else parameter.special
    if parameter.kind == LINES:
        items = [clean_text(str(item)) for item in (value or []) if clean_text(str(item))]
        return "\n".join(items) if items else parameter.special
    return clean_text(str(value or "")) or parameter.special


def _from_cell(parameter, value, where):
    """Текст клітинки → значення налаштування (слово типової поведінки → порожнє)."""
    if value is None or (isinstance(value, str) and not value.strip()):
        return [] if parameter.kind == LINES else (False if parameter.kind == BOOL else None if parameter.kind == INT
                                                   else "")
    if isinstance(value, date):
        value = f"{value:%d.%m.%Y}"  # «02.12.2026» Excel сам перетворює на дату
    if parameter.kind == BOOL:
        if isinstance(value, bool):
            return value
        word = clean_text(str(value)).lower()
        if word in _TRUE_WORDS or word in _FALSE_WORDS:
            return word in _TRUE_WORDS
        raise SettingsError(f"{where}: потрібно «{YES}» або «{NO}», а не «{value}».")
    if parameter.kind == INT:
        if isinstance(value, (int, float)) and not isinstance(value, bool) and value >= 0 and value == int(value):
            return int(value)
        text = clean_text(str(value))
        if text.lower() == parameter.special:
            return None
        if text.isdigit():
            return int(text)
        raise SettingsError(f"{where}: потрібне ціле число або «{parameter.special}», а не «{value}».")
    if parameter.kind == LINES:
        items = [clean_text(item) for item in _LINES_RE.split(str(value)) if clean_text(item)]
        return [] if [item.lower() for item in items] == [parameter.special] else items
    text = clean_text(str(value))
    return "" if text.lower() == parameter.special else text


def _header_row(sheet, required):
    """→ (номер рядка заголовків, {заголовок: номер колонки}) або None."""
    wanted = {name.lower(): name for name in required}
    for row in sheet.iter_rows(min_row=1, max_row=_HEADER_SEARCH_ROWS):
        columns = {}
        for cell in row:
            text = clean_text(str(cell.value or "")).lower()
            if text in wanted:
                columns[wanted[text]] = cell.column
        if len(columns) == len(required):
            return row[0].row, columns
    return None


def _read_general(sheet, file_name, data):
    """Заповнює data значеннями аркуша «Загальні». → ключі параметрів, яких на аркуші немає
    (книга попередньої версії - їх допише load_settings; поки що - типові значення)."""
    header = _header_row(sheet, (HEADER_VALUE, HEADER_KEY))
    if header is None:
        raise SettingsError(f"{file_name}, аркуш «{SHEET_GENERAL}»: немає рядка заголовків "
                            f"«{HEADER_VALUE}» і «{HEADER_KEY}».")
    header_row, columns = header
    by_key = {parameter.key: parameter for parameter in PARAMETERS}
    found = set()
    for row in sheet.iter_rows(min_row=header_row + 1):
        key = clean_text(str(row[columns[HEADER_KEY] - 1].value or ""))
        parameter = by_key.get(key)
        if parameter is None:
            continue
        where = f"{file_name}, аркуш «{SHEET_GENERAL}», рядок {row[0].row} («{parameter.label}»)"
        _set(data, key, _from_cell(parameter, row[columns[HEADER_VALUE] - 1].value, where))
        found.add(key)
    return [parameter.key for parameter in PARAMETERS if parameter.key not in found]


def _read_position_names(sheet):
    """→ [(індекс, коротка назва, повна назва)] у порядку аркуша."""
    header = _header_row(sheet, (HEADER_INDEX, HEADER_FULL))
    if header is None:
        return []
    header_row, columns = header
    short_column = (_header_row(sheet, (HEADER_SHORT,)) or (0, {}))[1].get(HEADER_SHORT)
    rows = []
    for row in sheet.iter_rows(min_row=header_row + 1):
        index = clean_text(str(row[columns[HEADER_INDEX] - 1].value or ""))
        if not index:
            continue
        short = clean_text(str(row[short_column - 1].value or "")) if short_column else ""
        rows.append((index, short, clean_text(str(row[columns[HEADER_FULL] - 1].value or ""))))
    return rows


def read_settings(path):
    """→ (налаштування, рядки «Назви посад», чого бракує в книзі: ключі
    параметрів і/або назва аркуша «Назви посад»; [] - книга повна)."""
    file_name = os.path.basename(path)
    try:
        workbook = load_workbook(path, data_only=True)
    except Exception as e:
        raise SettingsError(f"Не вдалось відкрити {file_name}: {e}") from e
    try:
        if SHEET_GENERAL not in workbook.sheetnames:
            raise SettingsError(f"У {file_name} немає аркуша «{SHEET_GENERAL}».")
        data = default_settings()
        missing = _read_general(workbook[SHEET_GENERAL], file_name, data)
        has_names = SHEET_POSITION_NAMES in workbook.sheetnames
        names = _read_position_names(workbook[SHEET_POSITION_NAMES]) if has_names else []
    finally:
        workbook.close()
    data["roster"]["position_names"] = {index: full for index, _, full in names if full}
    return data, names, missing + ([] if has_names else [SHEET_POSITION_NAMES])


def _band(sheet, row, text, fill, font, height, last_column):
    sheet.merge_cells(start_row=row, start_column=1, end_row=row, end_column=last_column)
    cell = sheet.cell(row, 1, text)
    cell.fill = fill
    cell.font = font
    cell.alignment = Alignment(vertical="center", wrap_text=True)
    sheet.row_dimensions[row].height = height


def _header(sheet, row, titles):
    for column, title in enumerate(titles, start=1):
        cell = sheet.cell(row, column, title)
        cell.fill = _HEADER_FILL
        cell.font = _HEADER_FONT
        cell.border = _HEADER_BORDER
        cell.alignment = _HEADER_ALIGN
    sheet.row_dimensions[row].height = 22


def _write_general(sheet, data):
    titles = (HEADER_NAME, HEADER_VALUE, HEADER_NOTE, HEADER_KEY)
    for column, width in zip("ABCD", (34, 45, 58, 30)):
        sheet.column_dimensions[column].width = width
    _band(sheet, 1, "Налаштування - загальні", _TITLE_FILL, _TITLE_FONT, 28, len(titles))
    _band(sheet, 2, _GENERAL_HINT, PatternFill(), _HINT_FONT, 45, len(titles))
    _header(sheet, 3, titles)
    sheet.freeze_panes = "A4"
    yes_no = _yes_no_validation(sheet)
    row = 4
    for section, parameters in SECTIONS:
        _section_band(sheet, row, section)
        row += 1
        for parameter in parameters:
            _write_parameter(sheet, row, parameter, _get(data, parameter.key), yes_no)
            row += 1


_GENERAL_COLUMNS = 4


def _yes_no_validation(sheet):
    validation = DataValidation(type="list", formula1=f'"{YES},{NO}"', allow_blank=False)
    sheet.add_data_validation(validation)
    return validation


def _section_band(sheet, row, section):
    _band(sheet, row, f"■ {section}", _SECTION_FILL, _SECTION_FONT, 24, _GENERAL_COLUMNS)


def _write_parameter(sheet, row, parameter, value, yes_no):
    value = _to_cell(parameter, value)
    cells = (
        (parameter.label, _LABEL_FILL, _BOLD),
        (value, _EDIT_FILL, None),
        (parameter.note, None, _NOTE_FONT),
        (parameter.key, None, _KEY_FONT),
    )
    for column, (text, fill, font) in enumerate(cells, start=1):
        cell = sheet.cell(row, column, text)
        cell.border = _BORDER
        cell.alignment = _WRAP
        if fill is not None:
            cell.fill = fill
        if font is not None:
            cell.font = font
    if parameter.kind == BOOL:
        yes_no.add(sheet.cell(row, 2))
    sheet.row_dimensions[row].height = _row_height(value, parameter.note)


def _row_height(value, note):
    lines = max(str(value if value is not None else "").count("\n") + 1, len(note) // 55 + 1)
    return max(18, 15 * lines)


def _write_position_names(sheet, names):
    titles = (HEADER_INDEX, HEADER_SHORT, HEADER_FULL)
    for column, width in zip("ABC", (26, 40, 110)):
        sheet.column_dimensions[column].width = width
    _band(sheet, 1, "Повні назви посад, яких бракує в штаті", _TITLE_FILL, _TITLE_FONT, 28, len(titles))
    _band(sheet, 2, _NAMES_HINT, PatternFill(), _HINT_FONT, 45, len(titles))
    _header(sheet, 3, titles)
    sheet.freeze_panes = "A4"
    for row, values in enumerate(names, start=4):
        _write_name_row(sheet, row, values)


def _write_name_row(sheet, row, values):
    for column, text in enumerate(values, start=1):
        cell = sheet.cell(row, column, text)
        cell.border = _BORDER
        cell.alignment = _WRAP
        if column == 1:
            cell.font = _KEY_FONT
        elif column == 2:
            cell.fill = _LABEL_FILL
        else:
            cell.fill = _EDIT_FILL


def _last_row(sheet, columns):
    """Останній рядок, де в перших columns колонках щось є."""
    for row in range(sheet.max_row, 0, -1):
        if any(sheet.cell(row, column).value not in (None, "") for column in range(1, columns + 1)):
            return row
    return 0


def _last_band(sheet):
    """Текст останньої смуги розділу («■ ...») на аркуші «Загальні»."""
    for row in range(sheet.max_row, 0, -1):
        text = clean_text(str(sheet.cell(row, 1).value or ""))
        if text.startswith("■ "):
            return text
    return ""


def _update_general(sheet):
    """Аркуш «Загальні» → поточна версія програми. Значення користувача не
    змінюються; назви й пояснення параметрів (сірі клітинки - програмні)
    оновлюються, а параметри, яких бракує, дописуються з типовими значеннями
    під смугою свого розділу в кінці аркуша. → чи щось змінилось."""
    header = (_header_row(sheet, (HEADER_NAME, HEADER_VALUE, HEADER_NOTE, HEADER_KEY))
              or _header_row(sheet, (HEADER_VALUE, HEADER_KEY)))
    if header is None:
        return False  # що не так - скаже read_settings
    header_row, columns = header
    by_key = {parameter.key: parameter for parameter in PARAMETERS}
    found = set()
    changed = False
    for row in range(header_row + 1, sheet.max_row + 1):
        parameter = by_key.get(clean_text(str(sheet.cell(row, columns[HEADER_KEY]).value or "")))
        if parameter is None:
            continue
        found.add(parameter.key)
        for title, text in ((HEADER_NAME, parameter.label), (HEADER_NOTE, parameter.note)):
            cell = sheet.cell(row, columns[title]) if title in columns else None
            if cell is not None and cell.value != text:
                cell.value = text
                changed = True
                value = sheet.cell(row, columns[HEADER_VALUE]).value
                sheet.row_dimensions[row].height = _row_height(value, parameter.note)
    row = _last_row(sheet, _GENERAL_COLUMNS) + 1
    band = _last_band(sheet)
    defaults = default_settings()
    yes_no = None
    for section, parameters in SECTIONS:
        new = [parameter for parameter in parameters if parameter.key not in found]
        if not new:
            continue
        if band != f"■ {section}":
            band = f"■ {section}"
            _section_band(sheet, row, section)
            row += 1
        for parameter in new:
            if parameter.kind == BOOL and yes_no is None:
                yes_no = _yes_no_validation(sheet)
            _write_parameter(sheet, row, parameter, _get(defaults, parameter.key), yes_no)
            row += 1
            changed = True
    return changed


def _update_in_place(path):
    """Доводить наявну книгу (попередньої версії) до поточної на місці, без
    копії й без повідомлення: аркуш «Загальні» - _update_general, аркуш
    «Назви посад» створюється, якщо його немає. Зберігає лише тоді, коли
    щось змінилось."""
    workbook = load_workbook(path)
    try:
        changed = _update_general(workbook[SHEET_GENERAL])
        if SHEET_POSITION_NAMES not in workbook.sheetnames:
            sheet = workbook.create_sheet(SHEET_POSITION_NAMES)
            sheet.sheet_properties.tabColor = "548235"
            _write_position_names(sheet, [])
            changed = True
        if changed:
            workbook.save(path)
        return changed
    finally:
        workbook.close()


def write_settings(path, data, names=()):
    """Записує книгу: data - налаштування (будова data.json), names -
    [(індекс посади, коротка назва, повна назва)] для аркуша «Назви посад»."""
    workbook = Workbook()
    general = workbook.active
    if general is None:
        general = workbook.create_sheet()
    general.title = SHEET_GENERAL
    general.sheet_properties.tabColor = "7F7F7F"
    _write_general(general, data)
    position_names = workbook.create_sheet(SHEET_POSITION_NAMES)
    position_names.sheet_properties.tabColor = "548235"
    _write_position_names(position_names, names)
    workbook.save(path)


def _legacy_settings(legacy_path):
    data = default_settings()
    with open(legacy_path, encoding="utf-8") as f:
        legacy = json.load(f)
    for parameter in PARAMETERS:
        value = _get(legacy, parameter.key)
        if value is not None:
            _set(data, parameter.key, value)
    return data


def load_settings(path, legacy_path=None):
    """→ (налаштування, повідомлення для користувача чи ""). Немає книги -
    створює її: з data.json попередньої версії (legacy_path), інакше з
    типових значень. Книгу попередньої версії мовчки доводить до поточної на
    місці (_update_in_place): значення користувача лишаються як є."""
    if not os.path.isfile(path):
        if legacy_path and os.path.isfile(legacy_path):
            data = _legacy_settings(legacy_path)
            message = (f"Створено {os.path.basename(path)} з {os.path.basename(legacy_path)} - далі налаштування "
                       f"лише в книзі, {os.path.basename(legacy_path)} можна видалити.")
        else:
            data = default_settings()
            message = f"Створено {os.path.basename(path)} з типовими значеннями - перевірте їх."
        write_settings(path, data)
        return data, message
    data, _, _ = read_settings(path)
    try:
        updated = _update_in_place(path)
    except OSError:
        return data, ""  # книга відкрита в Excel - оновиться наступного запуску; прочитано й так
    if updated:
        again, _, missing = read_settings(path)
        if again != data or missing:
            raise SettingsError(f"Не вдалось оновити {os.path.basename(path)} до поточної версії - "
                                "відновіть книгу з резервної копії resources.")
    return data, ""


def add_position_names(path, missing):
    """Дописує в «Назви посад» рядки штату без повної назви, яких там ще немає.
    missing - [(індекс, коротка назва)]. → кількість доданих рядків."""
    _, names, absent = read_settings(path)
    if SHEET_POSITION_NAMES in absent:
        _update_in_place(path)
    known = {index for index, _, _ in names}
    new = [(index, short, "") for index, short in missing if index and index not in known]
    if new:
        workbook = load_workbook(path)
        try:
            sheet = workbook[SHEET_POSITION_NAMES]
            row = max(_last_row(sheet, 3), 3) + 1
            for values in new:
                _write_name_row(sheet, row, values)
                row += 1
            workbook.save(path)
        finally:
            workbook.close()
    return len(new)
