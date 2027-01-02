"""Книга налаштувань resources/НАЛАШТУВАННЯ.xlsx - замість колишніх
resources/data.json, unit.json, ambiguous_callsign_overrides.json і
bk_synonym_crew_overrides.json.

Модуль лише цього проєкту (final_combat_report) - спільних модулів з іншими
проєктами немає; вигляд книги такий самий, як в інших генераторах.

Назви бригади, батальйону й підрозділів пишуться ЛИШЕ тут, у книзі: код бере
їх звідси, тож перейменування підрозділу - одна клітинка.

Аркуші:
- «Загальні» - параметр на рядок: Назва | Значення | Пояснення | Параметр
  (рядки шукаються за колонкою «Параметр», порядок довільний). Порожніх
  клітинок немає: «типову поведінку» позначає слово («авто», «немає»);
- «Положення військ» - абзаци розділу 2 звіту: Текст | Жирним;
- «Проблемні питання» - абзаци розділу 7: Текст;
- «Позивні» - Екіпаж | Позивний | ПІБ: позивний, що для цього екіпажу
  означає іншу людину, ніж знаходить пошук у СПИСКУ;
- «Синоніми БК» - Екіпаж | Запис витрати | Назва з таблиці БК: яку позицію
  таблиці БК брати для неофіційного запису витрати цього екіпажу.

load_settings → словник: unit (бригада, батальйон, підрозділи, посади,
файли), report (вміст звіту в будові колишнього data.json),
callsign_overrides {(екіпаж, позивний): ПІБ} і bk_overrides {(екіпаж,
запис витрати): назва з таблиці БК або None - не замінювати}."""
import json
import os
import re
from dataclasses import dataclass

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

SETTINGS_FILE_NAME = "НАЛАШТУВАННЯ.xlsx"
# Файли попередніх версій у resources/ - з них створюється книга, якщо її ще
# немає. data.json колись містив усе (розділи "unit" і *_overrides разом зі
# щоденним вмістом звіту), ще раніше - окремі файли.
LEGACY_DATA_FILE_NAME = "data.json"
LEGACY_UNIT_FILE_NAME = "unit.json"
LEGACY_CALLSIGN_FILE_NAME = "ambiguous_callsign_overrides.json"
LEGACY_BK_FILE_NAME = "bk_synonym_crew_overrides.json"
LEGACY_FILE_NAMES = (LEGACY_DATA_FILE_NAME, LEGACY_UNIT_FILE_NAME, LEGACY_CALLSIGN_FILE_NAME, LEGACY_BK_FILE_NAME)

SHEET_GENERAL = "Загальні"
SHEET_SITUATION = "Положення військ"
SHEET_PROBLEMS = "Проблемні питання"
SHEET_CALLSIGNS = "Позивні"
SHEET_BK = "Синоніми БК"

# Слова "типової поведінки" - замість порожньої клітинки.
AUTO = "авто"
NONE_WORD = "немає"
KEEP_AS_WRITTEN = "не замінювати"

TEXT = "text"
LINES = "lines"  # кілька значень - кожне з нового рядка клітинки (Alt+Enter)

HEADER_NAME = "Назва"
HEADER_VALUE = "Значення"
HEADER_NOTE = "Пояснення"
HEADER_KEY = "Параметр"
HEADER_TEXT = "Текст"
HEADER_BOLD = "Жирним"
HEADER_CREW = "Екіпаж"
HEADER_CALLSIGN = "Позивний"
HEADER_PIB = "ПІБ"
HEADER_SPEND = "Запис витрати"
HEADER_BK_ITEM = "Назва з таблиці БК"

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
_LINES_RE = re.compile(r"[\n;]")
_SPACES_RE = re.compile(r"[ \t   ]+")


class SettingsError(ValueError):
    """Помилка в книзі налаштувань - текст для користувача: де саме й що не так."""


@dataclass(frozen=True)
class Parameter:
    key: str  # шлях у словнику налаштувань: "unit.UNIT_BRIGADE"
    label: str
    note: str
    kind: str = TEXT
    # Слово типової поведінки (значення "не задано").
    special: str = ""
    # Без слова типової поведінки порожня клітинка - помилка, якщо значення обов'язкове.
    required: bool = True


_SUBDIVISION_NOTE = "Як підрозділ пишуть у повідомленнях Signal і в таблиці 5.1."

SECTIONS = (
    ("Бригада і батальйон", (
        Parameter("unit.UNIT_BRIGADE", "Бригада (скорочено)",
                  "Як у повідомленнях і в шапці звіту («КОМАНДИРУ …»), напр. «00 обрбр»."),
        Parameter("unit.BRIGADE_UPPERCASE_VARIANTS", "Інші написання бригади",
                  "Як ще бригаду пишуть у повідомленнях, напр. «00 ОБрБР» (кілька - кожне з нового рядка, "
                  f"Alt+Enter). У звіті замінюються на скорочену назву. «{NONE_WORD}» - інших написань немає.",
                  kind=LINES, special=NONE_WORD),
        Parameter("unit.UNIT_BATTALION", "Батальйон (скорочено)",
                  "Напр. «0 бат» - шапка звіту, назва файлу «Додаток №1 ПБД_<батальйон> <дата>.docx», розділ 5."),
        Parameter("unit.COMMANDER_TITLE", "Підпис: посада командира",
                  "Повна посада над підписом командира, напр. «Командир батальйону військової частини А0000». "
                  "Звання й ПІБ - зі СПИСКУ."),
        Parameter("unit.CHIEF_OF_STAFF_TITLE", "Підпис: посада начальника штабу",
                  "Повна посада над підписом начальника штабу. Звання й ПІБ - зі СПИСКУ."),
    )),
    ("Підрозділи батальйону", (
        Parameter("unit.UNIT_COMPANY_ONE", "Перша рота", _SUBDIVISION_NOTE),
        Parameter("unit.UNIT_COMPANY_TWO", "Друга рота",
                  _SUBDIVISION_NOTE + " Рядки, де згадано другу роту, першій не зараховуються."),
        Parameter("unit.UNIT_COMPANY_DSHR", "Десантно-штурмовий підрозділ",
                  _SUBDIVISION_NOTE + " Рядки підрозділу вогневої підтримки йому не зараховуються."),
        Parameter("unit.UNIT_COMPANY_RVP", "Підрозділ вогневої підтримки", _SUBDIVISION_NOTE),
        Parameter("unit.UNIT_COMPANY_ARTILLERY", "Мінометний підрозділ",
                  _SUBDIVISION_NOTE + " Його витрати в розділі 6 - з каналу артилерії й каналу діяльності."),
        Parameter("unit.UNIT_COMPANY_UAV", "Підрозділ ударних БпАК",
                  _SUBDIVISION_NOTE + " Також у розділі 1 (втрати противника)."),
        Parameter("unit.UAV_REPORT_LABEL", "Підрозділ ударних БпАК у розділі 6",
                  f"Підпис витрат БпАК у розділі 6 звіту. «{AUTO}» - назва підрозділу ударних БпАК великими літерами.",
                  special=AUTO),
        Parameter("unit.UNIT_COMPANY_UGV", "Підрозділ НРК",
                  _SUBDIVISION_NOTE + " Так починається підрозділ у звітах екіпажів НРК."),
        Parameter("unit.UNIT_COMPANY_RECONNAISSANCE", "Розвідувальний підрозділ",
                  _SUBDIVISION_NOTE + " Рядки підрозділу вогневої підтримки йому не зараховуються."),
        Parameter("unit.UNIT_COMPANY_ISV", "Інженерно-саперний підрозділ", _SUBDIVISION_NOTE),
        Parameter("unit.UNIT_COMPANY_COMMUNICATION", "Підрозділ зв'язку", _SUBDIVISION_NOTE),
        Parameter("unit.UNIT_COMPANY_EQUIPMENT_SUPPORT_PLATOON", "Підрозділ технічного забезпечення", _SUBDIVISION_NOTE),
        Parameter("unit.UNIT_COMPANY_SUPPORT_PLATOON", "Підрозділ матеріального забезпечення", _SUBDIVISION_NOTE),
        Parameter("unit.UNIT_COMPANY_INFIRMARY", "Медичний підрозділ", _SUBDIVISION_NOTE),
        Parameter("unit.ATTACHED_UNITS", "Придані підрозділи",
                  "Окремі рядки під «Придані підрозділи» в таблиці 5.1 (кілька - кожен з нового рядка, Alt+Enter). "
                  f"«{NONE_WORD}» - без них.", kind=LINES, special=NONE_WORD),
    )),
    ("Файли", (
        Parameter("unit.PERSONEL_LIST_SHEET_NAME", "Аркуш СПИСКУ",
                  "Аркуш resources/СПИСОК.xlsx з особовим складом (позивні, посади, звання для підпису)."),
        Parameter("unit.BK_UAV_FILE_NAME", "Таблиця БК БпАК",
                  "Файл у resources/, у який скрипт щодня дописує колонку залишків. "
                  f"«{AUTO}» - «БК <підрозділ ударних БпАК великими літерами>.xlsx».", special=AUTO),
    )),
    ("Шапка звіту", (
        Parameter("report.location_command_post.city", "КСП: населений пункт",
                  "«КСП – <населений пункт> <година>.00 <дата>» у шапці звіту.", required=False),
        Parameter("report.paragraph_one", "Розвідувальне зведення",
                  "Номер і дата для розділу 1: «Згідно з розвідувальним зведенням <…>.», напр. «№1 від 01.01.2026».",
                  required=False),
    )),
)
PARAMETERS = tuple(parameter for _, parameters in SECTIONS for parameter in parameters)

_GENERAL_HINT = ("Жовті клітинки - значення, решту не змінюйте. Назви бригади, батальйону й підрозділів пишуться "
                 "лише тут: перейменування підрозділу - одна клітинка. Слово «авто» чи «немає» означає, що "
                 "програма визначить значення сама.")

# Аркуші-таблиці: (назва, заголовок аркуша, підказка, колонки, ширини).
_TABLE_SHEETS = {
    SHEET_SITUATION: (
        "Положення військ - розділ 2 звіту",
        "Абзац на рядок, у порядку звіту. «Жирним» - фрази абзацу, які виділити жирним (кожна з нового рядка, "
        "Alt+Enter), напр. назви підрозділів і позивні.",
        (HEADER_TEXT, HEADER_BOLD), (120, 40),
    ),
    SHEET_PROBLEMS: (
        "Проблемні питання - розділ 7 звіту",
        "Абзац на рядок, у порядку звіту.",
        (HEADER_TEXT,), (140,),
    ),
    SHEET_CALLSIGNS: (
        "Позивні з винятками",
        "Позивний, який для цього екіпажу означає іншу людину, ніж знаходить пошук у СПИСКУ (той самий позивний "
        "у кількох людей тощо). Екіпаж і позивний - як у повідомленнях; ПІБ - як у СПИСКУ.",
        (HEADER_CREW, HEADER_CALLSIGN, HEADER_PIB), (25, 25, 45),
    ),
    SHEET_BK: (
        "Синоніми БК з винятками",
        "Коли неофіційний запис витрати («Витрата: …») однаково підходить під кілька позицій таблиці БК, тут "
        "вказано, яку позицію брати для цього екіпажу. Інакше береться позиція з найбільшим залишком. "
        f"«{KEEP_AS_WRITTEN}» - лишити запис як у повідомленні.",
        (HEADER_CREW, HEADER_SPEND, HEADER_BK_ITEM), (25, 30, 50),
    ),
}
TABLE_SHEETS = tuple(_TABLE_SHEETS)


def default_settings():
    """Налаштування без книги й без файлів попередньої версії - вигадані
    назви, які треба замінити своїми."""
    subdivisions = ("ONE", "TWO", "DSHR", "RVP", "ARTILLERY", "UAV", "UGV", "RECONNAISSANCE", "ISV",
                    "COMMUNICATION", "EQUIPMENT_SUPPORT_PLATOON", "SUPPORT_PLATOON", "INFIRMARY")
    unit = {
        "UNIT_BRIGADE": "00 обрбр",
        "BRIGADE_UPPERCASE_VARIANTS": ["00 ОБрБР"],
        "UNIT_BATTALION": "0 бат",
        "COMMANDER_TITLE": "Командир батальйону військової частини А0000",
        "CHIEF_OF_STAFF_TITLE": "Начальник штабу-заступник командира батальйону військової частини А0000",
        "UAV_REPORT_LABEL": "",
        "ATTACHED_UNITS": [],
        "PERSONEL_LIST_SHEET_NAME": "Аркуш1",
        "BK_UAV_FILE_NAME": "",
    }
    for number, role in enumerate(subdivisions, start=1):
        unit[f"UNIT_COMPANY_{role}"] = f"Підрозділ {number}"
    return {
        "unit": unit,
        "report": {"location_command_post": {"city": ""}, "paragraph_one": "", "paragraph_two": [],
                   "paragraph_seven": []},
        "callsign_overrides": {},
        "bk_overrides": {},
    }


def _clean(value, keep_lines=False):
    text = "" if value is None else str(value)
    if keep_lines:
        return "\n".join(_SPACES_RE.sub(" ", line).strip() for line in text.splitlines()).strip()
    return _SPACES_RE.sub(" ", text.replace("\n", " ")).strip()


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
    if parameter.kind == LINES:
        items = [_clean(item) for item in (value or []) if _clean(item)]
        return "\n".join(items) if items else parameter.special
    return _clean(value, keep_lines=True) or parameter.special


def _from_cell(parameter, value, where):
    """Текст клітинки → значення налаштування (слово типової поведінки → порожнє)."""
    if parameter.kind == LINES:
        items = [_clean(item) for item in _LINES_RE.split(str(value or "")) if _clean(item)]
        return [] if [item.lower() for item in items] == [parameter.special] else items
    # Розрив рядка в клітинці (Alt+Enter) - розрив рядка і в документі (напр. довга посада в підписі).
    text = _clean(value, keep_lines=True)
    if parameter.special and text.lower() == parameter.special:
        return ""
    if not text and parameter.required and not parameter.special:
        raise SettingsError(f"{where}: значення не заповнене.")
    return text


def _header_row(sheet, required):
    """→ (номер рядка заголовків, {заголовок: номер колонки}) або None."""
    wanted = {name.lower(): name for name in required}
    for row in sheet.iter_rows(min_row=1, max_row=_HEADER_SEARCH_ROWS):
        columns = {}
        for cell in row:
            text = _clean(cell.value).lower()
            if text in wanted:
                columns[wanted[text]] = cell.column
        if len(columns) == len(required):
            return row[0].row, columns
    return None


def _read_general(sheet, file_name, data):
    """Заповнює data значеннями аркуша «Загальні». → ключі параметрів, яких на аркуші немає."""
    header = _header_row(sheet, (HEADER_VALUE, HEADER_KEY))
    if header is None:
        raise SettingsError(f"{file_name}, аркуш «{SHEET_GENERAL}»: немає рядка заголовків "
                            f"«{HEADER_VALUE}» і «{HEADER_KEY}».")
    header_row, columns = header
    by_key = {parameter.key: parameter for parameter in PARAMETERS}
    found = set()
    for row in sheet.iter_rows(min_row=header_row + 1):
        key = _clean(row[columns[HEADER_KEY] - 1].value)
        parameter = by_key.get(key)
        if parameter is None:
            continue
        where = f"{file_name}, аркуш «{SHEET_GENERAL}», рядок {row[0].row} («{parameter.label}»)"
        _set(data, key, _from_cell(parameter, row[columns[HEADER_VALUE] - 1].value, where))
        found.add(key)
    return [parameter.key for parameter in PARAMETERS if parameter.key not in found]


def _read_table(sheet, file_name):
    """Рядки аркуша-таблиці → [(номер рядка, значення колонок у порядку
    _TABLE_SHEETS)] до останнього заповненого рядка. Порожні рядки всередині
    лишаються: в аркушах абзаців це порожній рядок у звіті."""
    titles = _TABLE_SHEETS[sheet.title][2]
    header = _header_row(sheet, titles)
    if header is None:
        raise SettingsError(f"{file_name}, аркуш «{sheet.title}»: немає рядка заголовків "
                            + ", ".join(f"«{title}»" for title in titles) + ".")
    header_row, columns = header
    rows = []
    for row in sheet.iter_rows(min_row=header_row + 1):
        rows.append((row[0].row, tuple(_clean(row[columns[title] - 1].value, keep_lines=True) for title in titles)))
    while rows and not any(rows[-1][1]):
        rows.pop()
    return rows


def _pair_key(crew, other):
    return crew.lower(), other.lower()


def _apply_tables(data, tables, file_name):
    report = data["report"]
    report["paragraph_two"] = [
        [text, [phrase for phrase in bold.split("\n") if phrase]] for _, (text, bold) in tables[SHEET_SITUATION]
    ]
    report["paragraph_seven"] = [text for _, (text,) in tables[SHEET_PROBLEMS]]
    for sheet_name, target in ((SHEET_CALLSIGNS, "callsign_overrides"), (SHEET_BK, "bk_overrides")):
        for row_number, (crew, other, value) in tables[sheet_name]:
            if not (crew or other or value):
                continue
            if not crew or not other or not value:
                raise SettingsError(f"{file_name}, аркуш «{sheet_name}», рядок {row_number}: потрібні всі три "
                                    "колонки.")
            if sheet_name == SHEET_BK and value.lower() == KEEP_AS_WRITTEN:
                value = None
            data[target][_pair_key(crew, other)] = value


def read_settings(path):
    """→ (налаштування, чи бракує в книзі параметрів/аркушів)."""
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
        tables = {name: [] for name in TABLE_SHEETS}
        for name in TABLE_SHEETS:
            if name in workbook.sheetnames:
                tables[name] = _read_table(workbook[name], file_name)
            else:
                missing.append(name)
    finally:
        workbook.close()
    _apply_tables(data, tables, file_name)
    return data, bool(missing)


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
    for column, width in zip("ABCD", (34, 45, 58, 40)):
        sheet.column_dimensions[column].width = width
    _band(sheet, 1, "Налаштування - загальні", _TITLE_FILL, _TITLE_FONT, 28, len(titles))
    _band(sheet, 2, _GENERAL_HINT, PatternFill(), _HINT_FONT, 45, len(titles))
    _header(sheet, 3, titles)
    sheet.freeze_panes = "A4"
    row = 4
    for section, parameters in SECTIONS:
        _band(sheet, row, f"■ {section}", _SECTION_FILL, _SECTION_FONT, 24, len(titles))
        row += 1
        for parameter in parameters:
            value = _to_cell(parameter, _get(data, parameter.key))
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
            lines = max(str(value).count("\n") + 1, len(parameter.note) // 55 + 1)
            sheet.row_dimensions[row].height = max(18, 15 * lines)
            row += 1


def _write_table(sheet, rows):
    title, hint, titles, widths = _TABLE_SHEETS[sheet.title]
    for column, width in enumerate(widths, start=1):
        sheet.column_dimensions[chr(ord("A") + column - 1)].width = width
    _band(sheet, 1, title, _TITLE_FILL, _TITLE_FONT, 28, len(titles))
    _band(sheet, 2, hint, PatternFill(), _HINT_FONT, 45, len(titles))
    _header(sheet, 3, titles)
    sheet.freeze_panes = "A4"
    for row, values in enumerate(rows, start=4):
        for column, text in enumerate(values, start=1):
            cell = sheet.cell(row, column, text)
            cell.border = _BORDER
            cell.alignment = _WRAP
            cell.fill = _EDIT_FILL


def _table_rows(data):
    report = data["report"]
    situation = []
    for entry in report.get("paragraph_two") or []:
        text, bold = entry if isinstance(entry, (list, tuple)) else (entry, [])
        situation.append((_clean(text, keep_lines=True),
                          "\n".join(_clean(phrase) for phrase in bold or [] if _clean(phrase))))
    callsigns = [(crew, callsign, pib) for (crew, callsign), pib in data["callsign_overrides"].items()]
    bk = [(crew, spend, KEEP_AS_WRITTEN if item is None else item)
          for (crew, spend), item in data["bk_overrides"].items()]
    return {
        SHEET_SITUATION: situation,
        SHEET_PROBLEMS: [(_clean(text, keep_lines=True),) for text in report.get("paragraph_seven") or []],
        SHEET_CALLSIGNS: callsigns,
        SHEET_BK: bk,
    }


def write_settings(path, data):
    """Записує книгу з налаштувань data (будова load_settings)."""
    workbook = Workbook()
    general = workbook.active
    if general is None:
        general = workbook.create_sheet()
    general.title = SHEET_GENERAL
    general.sheet_properties.tabColor = "7F7F7F"
    _write_general(general, data)
    rows = _table_rows(data)
    for name, color in zip(TABLE_SHEETS, ("548235", "BF8F00", "2F5597", "C55A11")):
        sheet = workbook.create_sheet(name)
        sheet.sheet_properties.tabColor = color
        _write_table(sheet, rows[name])
    try:
        workbook.save(path)
    except PermissionError as e:
        raise SettingsError(f"Не вдалось записати {os.path.basename(path)} - закрийте книгу в Excel і "
                            "запустіть програму ще раз.") from e


def _read_json(path):
    if not os.path.isfile(path):
        return {}
    try:
        with open(path, encoding="utf-8") as f:
            content = json.load(f)
    except (OSError, ValueError) as e:
        raise SettingsError(f"Не вдалось прочитати {os.path.basename(path)}: {e}") from e
    return content if isinstance(content, dict) else {}


def _pipe_keyed(raw):
    """{"екіпаж|ключ": значення, "_comment": …} → {(екіпаж, ключ): значення}."""
    pairs = {}
    for key, value in (raw or {}).items():
        if key.startswith("_") or "|" not in key:
            continue
        crew, other = (_clean(part) for part in key.split("|", 1))
        pairs[_pair_key(crew, other)] = value
    return pairs


def legacy_settings(resources_dir):
    """Налаштування з файлів попередньої версії в resources_dir або None, якщо їх немає."""
    paths = {name: os.path.join(resources_dir, name) for name in LEGACY_FILE_NAMES}
    if not any(os.path.isfile(path) for path in paths.values()):
        return None
    data = default_settings()
    merged = _read_json(paths[LEGACY_DATA_FILE_NAME])
    unit = {**_read_json(paths[LEGACY_UNIT_FILE_NAME]), **(merged.get("unit") or {})}
    for key, value in unit.items():
        if key in data["unit"] and value not in (None, "", []):
            data["unit"][key] = value
    report = data["report"]
    for key in ("paragraph_one", "paragraph_two", "paragraph_seven"):
        if merged.get(key):
            report[key] = merged[key]
    city = (merged.get("location_command_post") or {}).get("city")
    if city:
        report["location_command_post"]["city"] = city
    for target, section, file_name in (("callsign_overrides", "ambiguous_callsign_overrides", LEGACY_CALLSIGN_FILE_NAME),
                                       ("bk_overrides", "bk_synonym_crew_overrides", LEGACY_BK_FILE_NAME)):
        data[target] = {**_pipe_keyed(_read_json(paths[file_name])), **_pipe_keyed(merged.get(section))}
    return data


def load_settings(path, resources_dir):
    """→ (налаштування, повідомлення для користувача чи ""). Немає книги -
    створює її: з файлів попередньої версії в resources_dir, інакше з
    вигаданих типових назв. Книгу без якогось параметра чи аркуша (стара
    версія) дописує на місці, зберігши значення."""
    file_name = os.path.basename(path)
    if not os.path.isfile(path):
        data = legacy_settings(resources_dir)
        if data is not None:
            used = [name for name in LEGACY_FILE_NAMES if os.path.isfile(os.path.join(resources_dir, name))]
            message = (f"Створено {file_name} з {', '.join(used)} - далі налаштування лише в книзі, "
                       "ці файли можна видалити.")
        else:
            data = default_settings()
            message = (f"Створено {file_name} з вигаданими назвами - впишіть у ній свої бригаду, батальйон "
                       "і підрозділи.")
        write_settings(path, data)
        return data, message
    data, outdated = read_settings(path)
    if outdated:
        write_settings(path, data)
        return data, f"{file_name} доповнено новими параметрами (значення збережено)."
    return data, ""
