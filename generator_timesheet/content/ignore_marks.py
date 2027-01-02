"""Колонка "Ігнорувати" аркушів mis_match.xlsx (прохання користувача
29.12.2026: "автоматизацію на ігнорування прямо в mis_match, яка записує у
файл налаштувань").

Біля людини - випадний список: "ці дні", "до кінця місяця" чи одна з дат
рядка (на аркушах ручної перевірки - "так"). У звірках кілька днів можна
вписати самому: "26.12-28.12", "25.12, 28.12" (прохання користувача
29.12.2026: "якщо необхідно вибрати, які саме дні" і "щоб пропонувало дати").
Обране програма
переписує в НАЛАШТУВАННЯ.xlsx: у "Ігнорування розбіжностей", а з ручної
перевірки - у "Без ручної перевірки" (utils/project_settings.add_ignore_marks);
прибрати виняток - видалити рядок там. Те, за чим впізнати рядок, - у
прихованій колонці META_COL того ж рядка; нею ж рахується, скільки людей на
кожному аркуші (sheet_counts)."""

import json
import os
import re
from calendar import monthrange
from datetime import date, timedelta
from typing import NamedTuple

from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

from content.excel_compat import load_workbook
from content.oblik_timesheet import normalize_name
from content.unit_check_sheet import BORDER, CENTER, INPUT_FILL, style

HEADER = "Ігнорувати"
DAYS = "ці дні"
MONTH = "до кінця місяця"
REVIEWED = "так"
META_COL = 100  # прихована колонка поза всіма таблицями
WIDTH = 19

IGNORE_TABLE, REVIEW_TABLE = "ignore", "review"
_CHOICES = {IGNORE_TABLE: (DAYS, MONTH), REVIEW_TABLE: (REVIEWED,)}

# Підказка Excel біля клітинки звірки (не довша за 255 знаків).
PROMPT = "Кілька днів можна вписати самому: 26.12-28.12 чи 25.12, 28.12. Потім збережіть і закрийте файл."
_LIST_LIMIT = 255  # довшого випадного списку Excel не приймає - вважає файл пошкодженим
_DASHES = str.maketrans("–—−‒", "----")
_COMMA_DATE = re.compile(r"(?<![\d.,])(\d{1,2}),(0[1-9]|1[0-2])(?!\d|,\d)")  # "28,12" - кома цифрового блоку
_DATE_PART = re.compile(r"(\d{1,2})(?:[./](\d{1,2})(?:[./](\d{4}|\d{2}))?)?")
_LONGEST = 62  # днів в одному вписаному проміжку; довший - це описка


class Mark(NamedTuple):
    table: str  # IGNORE_TABLE чи REVIEW_TABLE
    check: str  # звірка (constants.IGNORE_LIST_KEYS); ручної перевірки - ""
    name: str
    start: date
    end: date


class Problem(NamedTuple):
    """Вписане в клітинку "Ігнорувати", якого програма не взяла."""

    sheet: str
    name: str
    text: str


class SheetCount(NamedTuple):
    title: str
    people: int  # різних людей у таблицях аркуша
    rows: int  # рядків з людиною чи записом
    message: int  # скільки людей у тексті під таблицею; тексту немає - 0


def _write_meta(ws, row, meta):
    ws.cell(row=row, column=META_COL, value=json.dumps(meta, ensure_ascii=False))
    ws.column_dimensions[get_column_letter(META_COL)].hidden = True


def note_person(ws, row, name):
    """Рядок людини без списку "Ігнорувати" (таке не відкладають) - лише щоб
    порахувати людей аркуша."""
    _write_meta(ws, row, {"name": str(name or "")})


def note_message(ws, row, people):
    _write_meta(ws, row, {"message": people})


def add_choice(ws, row, col, *, name, check, days, rows=1, table=IGNORE_TABLE):
    """Клітинка "Ігнорувати" (row, col) людини name, об'єднана на rows рядків.
    check - звірка (None - такої таблиці винятків немає), days - дні, які
    прибрати. Без імені, звірки чи днів списку немає - клітинка порожня."""
    if rows > 1:
        ws.merge_cells(start_row=row, start_column=col, end_row=row + rows - 1, end_column=col)
    for line in range(row, row + rows):
        style(ws.cell(row=line, column=col), alignment=CENTER, border=BORDER)
    if not (name and days and check is not None):
        note_person(ws, row, name)
        return
    days = sorted(set(days))
    cell = ws.cell(row=row, column=col)
    cell.fill = INPUT_FILL
    if table == IGNORE_TABLE:
        cell.number_format = "@"  # вписане "28.12" лишається текстом, а не стає датою чи числом
    _validation(ws, table, days).add(cell)
    _write_meta(ws, row, {"name": str(name), "check": check, "table": table, "col": col,
                          "days": [day.isoformat() for day in days]})


def _options(table, days):
    """Випадний список рядка з днями days: варіанти таблиці винятків, а в
    звірках - ще й кожна дата. Не влазить - без найдавніших дат: їх можна
    вписати."""
    choices = list(_CHOICES[table])
    dates = [f"{day:%d.%m}" for day in days] if table == IGNORE_TABLE else []
    while len(",".join(choices + dates)) > _LIST_LIMIT:
        del dates[0]
    return choices + dates


def _validation(ws, table, days):
    """Випадний список, спільний для клітинок аркуша з тими самими варіантами.
    У звірках, крім вибору зі списку, клітинка приймає вписані дні."""
    formula = f'"{",".join(_options(table, days))}"'
    for validation in ws.data_validations.dataValidation:
        if validation.formula1 == formula:
            return validation
    validation = DataValidation(type="list", formula1=formula, allow_blank=True)
    if table == IGNORE_TABLE:
        validation.promptTitle, validation.prompt = HEADER, PROMPT
        validation.showInputMessage = True
    else:
        validation.error = "Оберіть зі списку або лишіть порожнім."
        validation.showErrorMessage = True
    ws.add_data_validation(validation)
    return validation


def _meta(row):
    value = row[META_COL - 1] if len(row) >= META_COL else None
    if not isinstance(value, str) or not value.startswith("{"):
        return None
    try:
        return json.loads(value)
    except ValueError:
        return None


def _sheet_rows(path):
    """[(назва аркуша, [рядки значень])] книги path; файлу немає - []."""
    if not os.path.exists(path):
        return []
    workbook = load_workbook(path, read_only=True, data_only=True)
    try:
        return [(ws.title, list(ws.iter_rows(max_col=META_COL, values_only=True))) for ws in workbook.worksheets]
    finally:
        workbook.close()


def _ranges(days):
    ranges = []
    for day in days:
        if ranges and day == ranges[-1][1] + timedelta(days=1):
            ranges[-1][1] = day
        else:
            ranges.append([day, day])
    return ranges


def _answer_text(value):
    """Вміст клітинки текстом. Датою чи числом вписане стає, лише якщо клітинка
    втратила текстовий формат (напр. у неї вставили копію іншої)."""
    if isinstance(value, date):
        return value.strftime("%d.%m.%Y")
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    return " ".join(str(value or "").split())


def _part(text):
    """(день, місяць, рік) з "28", "28.12" чи "28.12.2026" (чого не вписано -
    None); не дата - None."""
    match = _DATE_PART.fullmatch(text.strip("."))
    if not match:
        return None
    day, month, year = (int(value) if value else None for value in match.groups())
    return day, month, year + 2000 if year is not None and year < 100 else year


def _dates(part, other, row_days):
    """Дати, якими може бути частина part: чого в ній бракує - з другої межі
    проміжку other ("26-28.12") і з дат рядка."""
    day, month, year = part
    month, year = month or other[1], year or other[2]
    if month is None:  # лише число - у місяцях рядка
        months = {(known.year, known.month) for known in row_days}
    else:
        years = [year] if year else range(row_days[0].year - 1, row_days[-1].year + 2)
        months = [(candidate, month) for candidate in years]
    found = []
    for known_year, known_month in months:
        try:
            found.append(date(known_year, known_month, day))
        except ValueError:  # 31.11
            continue
    return sorted(found)


def _periods(token, row_days):
    """[(початок, кінець)] вписаного "28.12" чи "26.12-28.12", що зачіпають дні
    рядка row_days; не дата чи таких днів у рядку немає - []."""
    parts = [_part(side) for side in token.split("-")]
    if len(parts) > 2 or None in parts:
        return []
    ends = _dates(parts[-1], parts[0], row_days)
    periods = []
    for start in _dates(parts[0], parts[-1], row_days):
        end = next((day for day in ends if day >= start), None)
        if end and (end - start).days < _LONGEST and any(start <= day <= end for day in row_days):
            periods.append((start, end))
    return periods


def _typed(text, row_days):
    """([(початок, кінець)], [не взяте]) з вписаних у клітинку днів. Кожна
    частина має зачіпати дні рядка - інакше це, найімовірніше, описка."""
    text = re.sub(r"\s*-\s*", "-", text.translate(_DASHES))
    periods, unknown = [], []
    for token in re.split(r"[\s,;]+", _COMMA_DATE.sub(r"\1.\2", text)):
        if token:
            found = _periods(token, row_days)
            periods += found
            if not found:
                unknown.append(token)
    return periods, unknown


def _marks(meta, value):
    """([Mark], [не взяте]) з вмісту клітинки "Ігнорувати" рядка meta."""
    text = _answer_text(value)
    if not text:
        return [], []
    table, answer, unknown = meta["table"], text.casefold(), []
    days = [date.fromisoformat(day) for day in meta["days"]]
    if answer not in _CHOICES[table]:
        if table != IGNORE_TABLE:
            return [], [text]
        typed, unknown = _typed(answer, days)
        periods = _ranges(sorted({start + timedelta(days=offset) for start, end in typed
                                  for offset in range((end - start).days + 1)}))
    elif answer == MONTH:
        last = days[-1]
        periods = [(days[0], last.replace(day=monthrange(last.year, last.month)[1]))]
    elif table == REVIEW_TABLE:
        periods = [(day, day) for day in days]
    else:
        periods = _ranges(days)
    return [Mark(table, meta["check"], meta["name"], start, end) for start, end in periods], unknown


def read_marks(path, problems=None):
    """[Mark] усього позначеного "Ігнорувати" у mis_match.xlsx (path); файлу
    немає - [], прочитати не вдалося - None. Вписане, але не взяте, додається в
    problems ([Problem]), якщо список передано."""
    try:
        marks, unknown = [], []
        for title, rows in _sheet_rows(path):
            for row in rows:
                meta = _meta(row)
                if meta and meta.get("col"):
                    found, rest = _marks(meta, row[meta["col"] - 1])
                    marks.extend(found)
                    if rest:
                        unknown.append(Problem(title, meta["name"], ", ".join(rest)))
    except Exception:  # noqa: BLE001 - пошкоджена книга не має спиняти генерацію
        return None
    if problems is not None:
        problems.extend(unknown)
    return list(dict.fromkeys(marks))


def sheet_counts(path):
    """[SheetCount] аркушів звірок mis_match.xlsx (path), у порядку книги;
    аркуші без людей і тексту - пропущено."""
    counts = []
    for title, rows in _sheet_rows(path):
        names, lines, message = set(), 0, 0
        for row in rows:
            meta = _meta(row)
            if not meta:
                continue
            if "message" in meta:
                message = meta["message"]
                continue
            lines += 1
            if meta["name"]:
                names.add(normalize_name(meta["name"]))
        if lines or message:
            counts.append(SheetCount(title, len(names), lines, message))
    return counts
