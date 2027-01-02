"""Книга налаштувань resources/НАЛАШТУВАННЯ.xlsx (замість колишнього data.json).

Модуль лише цього проєкту (generator_bn_and_map) - спільних модулів з іншими
проєктами немає; вигляд книги такий самий, як в інших генераторах.

У книзі - лише те, що штаб вводить руками: позначення підрозділу, номер і час
БН за замовчуванням, кодова назва КСП, поля CSV для Дельти. Назви підрозділів
пишуться ЛИШЕ тут: шапка БН, назви файлів і карта беруть їх звідси, тож
перейменування - одна клітинка. Решту (текст-шаблон БН, штабні рішення, коди
SIDC, кеш ПБД) веде програма в data_auto.json - див. content/data_store.py.

Аркуш «Загальні» - параметр на рядок: Назва | Значення | Пояснення | Параметр
(рядки шукаються за колонкою «Параметр», порядок довільний). load_settings
повертає словник тієї самої будови, що й колишній data.json:
{"unit": {…}, "bn": {…}, "map": {…}}; незаповнені необов'язкові параметри
в ньому відсутні (програма бере для них типову поведінку)."""
import datetime
import json
import os
import re
from dataclasses import dataclass

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

SETTINGS_FILE_NAME = "НАЛАШТУВАННЯ.xlsx"
LEGACY_DATA_FILE_NAME = "data.json"
SHEET_GENERAL = "Загальні"

HEADER_NAME = "Назва"
HEADER_VALUE = "Значення"
HEADER_NOTE = "Пояснення"
HEADER_KEY = "Параметр"

UNIT = "unit"
BN = "bn"
MAP = "map"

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
# Значення - текст: інакше Excel перетворить «06.00» на число чи дату.
_TEXT_FORMAT = "@"

_HEADER_SEARCH_ROWS = 10
_SPACES_RE = re.compile(r"\s+")
_TIME_RE = re.compile(r"\d{1,2}[.:]\d{2}")


class SettingsError(ValueError):
    """Помилка в книзі налаштувань - текст для користувача: де саме й що не так."""


@dataclass(frozen=True)
class Parameter:
    section: str  # розділ колишнього data.json: "unit", "bn" чи "map"
    key: str      # ключ у цьому розділі
    label: str
    note: str
    required: bool = True


SECTIONS = (
    ("Підрозділ", (
        Parameter(UNIT, "SHORT_UNIT_BATTALION", "Батальйон коротко",
                  "Шапка й підпис БН ({battalion}), назви файлів БН і карти (великими літерами), "
                  "назва БРО на карті. Напр. «0 бат»."),
        Parameter(UNIT, "SHORT_UNIT_BRIGADE", "Бригада (військова частина) коротко",
                  "Шапка БН ({brigade}). Напр. «A0000»."),
        Parameter(UNIT, "FULL_UNIT_BUT", "Батальйон повністю (родовий відмінок)",
                  "Текст БН ({full_unit_but}). Напр. «батальйону A0000»."),
        Parameter(UNIT, "FULL_MILITARY_UNIT", "Військова частина (родовий відмінок)",
                  "Текст БН ({full_military_unit}). Напр. «військової частини A0000»."),
    )),
    ("Бойовий наказ", (
        Parameter(BN, "NUMBER", "Номер БН за замовчуванням",
                  "Відповідь за замовчуванням на питання «Номер бойового наказу» при запуску. "
                  "Порожньо - без підказки.", required=False),
        Parameter(BN, "TIME", "Час БН за замовчуванням (ГГ.ХХ)",
                  "Відповідь за замовчуванням на питання «Час» при запуску. Порожньо - 06.00.", required=False),
        Parameter(BN, "KSP_NAME", "Кодова назва КСП",
                  "Назва, якою КСП згадується в тексті ({ksp_name}); у наказі вона замінюється на КСП з ПБД. "
                  "Порожньо - немає.", required=False),
    )),
    ("Карта (CSV для Дельти)", (
        Parameter(MAP, "STAFF_COMMENT", "Коментар штабу",
                  "Колонка staff_comments у «БП дельта.csv». Напр. «A0000 /0 бат». Порожньо - без коментаря.",
                  required=False),
        Parameter(MAP, "RELIABILITY", "Достовірність",
                  "Колонка reliability_credibility, напр. «A2». Порожньо - не заповнюється.", required=False),
        Parameter(MAP, "PLATFORM_TYPE", "Тип платформи",
                  "Колонка platform_type, напр. «AIRREC». Порожньо - не заповнюється.", required=False),
    )),
)
PARAMETERS = tuple(parameter for _, parameters in SECTIONS for parameter in parameters)

_GENERAL_HINT = ("Жовті клітинки - значення, решту не змінюйте. Назви підрозділів пишуться лише тут: "
                 "перейменування - одна клітинка. Текст-шаблон БН, коди SIDC і кеш ПБД веде програма "
                 "в data_auto.json.")


def default_settings():
    """Налаштування без книги й без data.json - вигадані назви, які треба замінити своїми."""
    return {
        UNIT: {
            "SHORT_UNIT_BATTALION": "0 бат",
            "SHORT_UNIT_BRIGADE": "A0000",
            "FULL_UNIT_BUT": "батальйону A0000",
            "FULL_MILITARY_UNIT": "військової частини A0000",
        },
        BN: {"TIME": "06.00"},
        MAP: {"STAFF_COMMENT": "A0000 /0 бат", "RELIABILITY": "A2", "PLATFORM_TYPE": "AIRREC"},
    }


def _clean(value):
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    elif isinstance(value, (datetime.time, datetime.datetime)):
        value = value.strftime("%H.%M")
    return _SPACES_RE.sub(" ", "" if value is None else str(value)).strip()


def _header_row(sheet):
    """→ (номер рядка заголовків, {заголовок: номер колонки}) або None."""
    wanted = {HEADER_VALUE.lower(): HEADER_VALUE, HEADER_KEY.lower(): HEADER_KEY}
    for row in sheet.iter_rows(min_row=1, max_row=_HEADER_SEARCH_ROWS):
        columns = {wanted[_clean(cell.value).lower()]: cell.column
                   for cell in row if _clean(cell.value).lower() in wanted}
        if len(columns) == len(wanted):
            return row[0].row, columns
    return None


def _check(parameter, value, where):
    if not value and parameter.required:
        raise SettingsError(f"{where} («{parameter.label}»): значення не заповнене.")
    if parameter.key == "TIME" and value and not _TIME_RE.fullmatch(value):
        raise SettingsError(f"{where} («{parameter.label}»): «{value}» - час має бути у форматі ГГ.ХХ, напр. 06.00.")


def _empty_data():
    return {UNIT: {}, BN: {}, MAP: {}}


def read_settings(path):
    """→ (налаштування, чи бракує в книзі параметрів). Незаповнене обов'язкове
    значення чи неправильний час - SettingsError з місцем у книзі."""
    file_name = os.path.basename(path)
    try:
        workbook = load_workbook(path, data_only=True)
    except Exception as e:
        raise SettingsError(f"Не вдалось відкрити {file_name}: {e}") from e
    try:
        if SHEET_GENERAL not in workbook.sheetnames:
            raise SettingsError(f"У {file_name} немає аркуша «{SHEET_GENERAL}».")
        sheet = workbook[SHEET_GENERAL]
        header = _header_row(sheet)
        if header is None:
            raise SettingsError(f"{file_name}, аркуш «{SHEET_GENERAL}»: немає рядка заголовків "
                                f"«{HEADER_VALUE}» і «{HEADER_KEY}».")
        header_row, columns = header
        by_key = {parameter.key: parameter for parameter in PARAMETERS}
        data = _empty_data()
        found = set()
        for row in sheet.iter_rows(min_row=header_row + 1):
            parameter = by_key.get(_clean(row[columns[HEADER_KEY] - 1].value))
            if parameter is None:
                continue
            value = _clean(row[columns[HEADER_VALUE] - 1].value)
            _check(parameter, value, f"{file_name}, аркуш «{SHEET_GENERAL}», рядок {row[0].row}")
            if value:
                data[parameter.section][parameter.key] = value
            found.add(parameter.key)
    finally:
        workbook.close()
    # Параметра немає в книзі (стара версія) - книга дописується порожнім
    # рядком, і програма просить його вписати, а не бере вигадане значення.
    return data, len(found) < len(PARAMETERS)


def _band(sheet, row, text, fill, font, height, last_column):
    sheet.merge_cells(start_row=row, start_column=1, end_row=row, end_column=last_column)
    cell = sheet.cell(row, 1, text)
    cell.fill = fill
    cell.font = font
    cell.alignment = Alignment(vertical="center", wrap_text=True)
    sheet.row_dimensions[row].height = height


def write_settings(path, data):
    """Записує книгу з налаштувань data ({"unit": {…}, "bn": {…}, "map": {…}})."""
    titles = (HEADER_NAME, HEADER_VALUE, HEADER_NOTE, HEADER_KEY)
    workbook = Workbook()
    sheet = workbook.active
    if sheet is None:
        sheet = workbook.create_sheet()
    sheet.title = SHEET_GENERAL
    sheet.sheet_properties.tabColor = "7F7F7F"
    for column, width in zip("ABCD", (34, 40, 62, 26)):
        sheet.column_dimensions[column].width = width
    _band(sheet, 1, "Налаштування - загальні", _TITLE_FILL, _TITLE_FONT, 28, len(titles))
    _band(sheet, 2, _GENERAL_HINT, PatternFill(), _HINT_FONT, 30, len(titles))
    for column, title in enumerate(titles, start=1):
        cell = sheet.cell(3, column, title)
        cell.fill = _HEADER_FILL
        cell.font = _HEADER_FONT
        cell.border = _HEADER_BORDER
        cell.alignment = _HEADER_ALIGN
    sheet.freeze_panes = "A4"
    row = 4
    for section, parameters in SECTIONS:
        _band(sheet, row, f"■ {section}", _SECTION_FILL, _SECTION_FONT, 24, len(titles))
        row += 1
        for parameter in parameters:
            value = _clean((data.get(parameter.section) or {}).get(parameter.key))
            cells = (
                (parameter.label, _LABEL_FILL, _BOLD),
                (value or None, _EDIT_FILL, None),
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
            sheet.cell(row, 2).number_format = _TEXT_FORMAT
            sheet.row_dimensions[row].height = max(18, 15 * (len(parameter.note) // 60 + 1))
            row += 1
    try:
        workbook.save(path)
    except PermissionError as e:
        raise SettingsError(f"Не вдалось записати {os.path.basename(path)} - закрийте книгу в Excel і "
                            "запустіть програму ще раз.") from e


def legacy_settings(legacy_path):
    """data.json попередньої версії → (налаштування, [поля data.json, яких книга
    не має]). Чого в ньому немає, лишається порожнім: обов'язкове програма
    попросить вписати."""
    try:
        with open(legacy_path, encoding="utf-8") as f:
            content = json.load(f) or {}
        if not isinstance(content, dict):
            raise ValueError("очікується об'єкт {…}")
    except (OSError, ValueError) as e:
        raise SettingsError(f"Не вдалось прочитати {os.path.basename(legacy_path)}: {e}") from e
    data = _empty_data()
    known = {(parameter.section, parameter.key) for parameter in PARAMETERS}
    for parameter in PARAMETERS:
        value = _clean((content.get(parameter.section) or {}).get(parameter.key))
        if value:
            data[parameter.section][parameter.key] = value
    skipped = [key for key in content if key not in data]
    skipped += [f"{section}.{key}" for section in data for key in (content.get(section) or {})
                if (section, key) not in known]
    return data, skipped


def load_settings(path, legacy_path=None):
    """→ (налаштування, повідомлення для користувача чи ""). Немає книги -
    створює її: з data.json попередньої версії (legacy_path), інакше з
    вигаданих назв. Книгу без якогось параметра (стара версія) дописує на
    місці, зберігши значення. Помилка в значенні - SettingsError з місцем у книзі."""
    file_name = os.path.basename(path)
    if not os.path.isfile(path):
        if legacy_path and os.path.isfile(legacy_path):
            legacy_name = os.path.basename(legacy_path)
            data, skipped = legacy_settings(legacy_path)
            message = (f"Створено {file_name} з {legacy_name} - далі налаштування лише в книзі, "
                       f"{legacy_name} можна видалити.")
            if skipped:
                message += f" Не перенесено (програма їх не використовує): {', '.join(skipped)}."
        else:
            data = default_settings()
            message = f"Створено {file_name} з вигаданими назвами - впишіть у ній свої."
        write_settings(path, data)
        return read_settings(path)[0], message
    data, outdated = read_settings(path)
    if outdated:
        write_settings(path, data)
        return read_settings(path)[0], f"{file_name} доповнено новими параметрами (значення збережено)."
    return data, ""
