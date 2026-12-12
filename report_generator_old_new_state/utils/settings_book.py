"""Книга налаштувань resources/НАЛАШТУВАННЯ.xlsx (замість колишнього data.json).

Модуль лише цього проєкту (report_generator_old_new_state) - спільних модулів з іншими
проєктами немає; вигляд книги такий самий, як в інших генераторах.

Назви військової частини й батальйону пишуться ЛИШЕ тут, у книзі: шаблони
рапортів беруть їх звідси, тож перейменування - одна клітинка.

Аркуш «Загальні» - параметр на рядок: Назва | Значення | Пояснення | Параметр
(рядки шукаються за колонкою «Параметр», порядок довільний). load_settings
повертає словник тієї самої будови, що й колишній data.json ({"unit": {…}})."""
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
_SPACES_RE = re.compile(r"\s+")


class SettingsError(ValueError):
    """Помилка в книзі налаштувань - текст для користувача: де саме й що не так."""


@dataclass(frozen=True)
class Parameter:
    key: str  # ключ розділу "unit" колишнього data.json
    label: str
    note: str


SECTIONS = (
    ("Військова частина і батальйон", (
        Parameter("FULL_MILITARY_UNIT", "Військова частина (родовий відмінок)",
                  "Після посади в рапортах і в «Командиру …», напр. «військової частини А0000»."),
        Parameter("BATTALION_GENITIVE", "Батальйон (родовий відмінок)",
                  "Рапорт на переміщення: «…для підвищення бойової готовності <батальйон> <військова "
                  "частина>…», напр. «0 батальйону»."),
    )),
    ("Файли", (
        Parameter("PERSONEL_LIST_SHEET_NAME", "Аркуш СПИСКУ",
                  "Аркуш зі штатом в обох файлах - resources/СТАРИЙ_СПИСОК і resources/НОВИЙ_СПИСОК."),
    )),
)
PARAMETERS = tuple(parameter for _, parameters in SECTIONS for parameter in parameters)

_GENERAL_HINT = ("Жовті клітинки - значення, решту не змінюйте. Назви військової частини й батальйону пишуться "
                 "лише тут: перейменування - одна клітинка.")


def default_settings():
    """Налаштування без книги й без data.json - вигадані назви, які треба замінити своїми."""
    return {"unit": {
        "FULL_MILITARY_UNIT": "військової частини А0000",
        "BATTALION_GENITIVE": "0 батальйону",
        "PERSONEL_LIST_SHEET_NAME": "Аркуш1",
    }}


def _clean(value):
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


def read_settings(path):
    """→ (налаштування, чи бракує в книзі параметрів). Порожнє значення - SettingsError."""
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
        # Параметра немає в книзі (стара версія) - порожнє значення: книга
        # дописується, і програма просить його вписати, а не бере вигадане.
        data = {"unit": {parameter.key: "" for parameter in PARAMETERS}}
        found = set()
        for row in sheet.iter_rows(min_row=header_row + 1):
            parameter = by_key.get(_clean(row[columns[HEADER_KEY] - 1].value))
            if parameter is None:
                continue
            value = _clean(row[columns[HEADER_VALUE] - 1].value)
            if not value:
                raise SettingsError(f"{file_name}, аркуш «{SHEET_GENERAL}», рядок {row[0].row} "
                                    f"(«{parameter.label}»): значення не заповнене.")
            data["unit"][parameter.key] = value
            found.add(parameter.key)
    finally:
        workbook.close()
    return data, len(found) < len(PARAMETERS)


def _band(sheet, row, text, fill, font, height, last_column):
    sheet.merge_cells(start_row=row, start_column=1, end_row=row, end_column=last_column)
    cell = sheet.cell(row, 1, text)
    cell.fill = fill
    cell.font = font
    cell.alignment = Alignment(vertical="center", wrap_text=True)
    sheet.row_dimensions[row].height = height


def write_settings(path, data):
    """Записує книгу з налаштувань data ({"unit": {…}})."""
    titles = (HEADER_NAME, HEADER_VALUE, HEADER_NOTE, HEADER_KEY)
    workbook = Workbook()
    sheet = workbook.active
    if sheet is None:
        sheet = workbook.create_sheet()
    sheet.title = SHEET_GENERAL
    sheet.sheet_properties.tabColor = "7F7F7F"
    for column, width in zip("ABCD", (34, 45, 58, 30)):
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
            cells = (
                (parameter.label, _LABEL_FILL, _BOLD),
                (_clean(data["unit"].get(parameter.key)), _EDIT_FILL, None),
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
            sheet.row_dimensions[row].height = max(18, 15 * (len(parameter.note) // 55 + 1))
            row += 1
    try:
        workbook.save(path)
    except PermissionError as e:
        raise SettingsError(f"Не вдалось записати {os.path.basename(path)} - закрийте книгу в Excel і "
                            "запустіть програму ще раз.") from e


def _legacy_settings(legacy_path):
    """data.json попередньої версії → налаштування. Чого в ньому немає, лишається
    порожнім - програма попросить це вписати."""
    try:
        with open(legacy_path, encoding="utf-8") as f:
            unit = (json.load(f) or {}).get("unit") or {}
    except (OSError, ValueError, AttributeError) as e:
        raise SettingsError(f"Не вдалось прочитати {os.path.basename(legacy_path)}: {e}") from e
    return {"unit": {parameter.key: _clean(unit.get(parameter.key)) for parameter in PARAMETERS}}


def load_settings(path, legacy_path=None):
    """→ (налаштування, повідомлення для користувача чи ""). Немає книги -
    створює її: з data.json попередньої версії (legacy_path), інакше з
    вигаданих назв. Книгу без якогось параметра (стара версія) дописує на
    місці, зберігши значення. Незаповнене значення - SettingsError з місцем у книзі."""
    file_name = os.path.basename(path)
    if not os.path.isfile(path):
        if legacy_path and os.path.isfile(legacy_path):
            data = _legacy_settings(legacy_path)
            message = (f"Створено {file_name} з {os.path.basename(legacy_path)} - далі налаштування лише в книзі, "
                       f"{os.path.basename(legacy_path)} можна видалити.")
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
