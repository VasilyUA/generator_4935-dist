"""Книга ОБЛІК ППП з resources/addons - журнал подій (самовільне залишення
частини, травми й поранення, стягнення, зникнення безвісти, різне...), а не
облік днів: рядок - подія з датами рапорту й наказів, без періоду "з-по", як
у book61 чи ЦВС. Тож з нею звіряються лише статуси групи "ОБЛІК ППП: має бути
запис" (НАЛАШТУВАННЯ.xlsx; utils/status_rules.py::PPP_RULE_BY_STATUS), за
правилами (рішення користувача 08.12.2026; звірка -
content/addon_mismatch_checker.py):

- alcohol - алкоголь чи наркотики на аркушах стягнень і "РІЗНЕ": Задув.
  увесь місяць події;
- arrest - арешт, тримання під вартою, гауптвахта, будь-який аркуш: Аршт;
- szch - рядок аркуша "СЗЧ": СЗЧ з рапорту до повернення;
- missing - рядок аркуша "ЗНИКЛІ БЕЗВІСТІ": БЗ з рапорту до повернення;
- combat - аркуш травм і поранень, поранення чи бойове травмування (але не
  "не підтвердилось"): БПШП/ВПБП.

Дата події - найраніша правдоподібна дата рядка (клітинка-дата чи
"дд.мм.рррр" у тексті рапорту чи наказу, крім колонки повернення): рік не
раніше _EARLIEST_YEAR і не далі за ADDON_IMPLAUSIBLE_FUTURE_DAYS від
сьогодні. Описки року ("2062", "29.70.2024") мовчки пропускаються: у кожному
рядку реальної книги є й правильна дата. Повернення - найраніша така дата в
колонці "...поверн..." (не раніше події); без неї запис відкритий.

Книга велика лише на вигляд: аркуш травм має мільйони порожніх стилізованих
клітинок, і звичайне відкриття (addon_reader.load_addon_workbook) тривало
47 с. Тут книга читається потоково (read_only) і на кожному аркуші лише до
_EMPTY_ROWS_TO_STOP порожніх рядків поспіль. Аркуш впізнається за назвою
(_ROLE_SHEETS), колонки - за заголовками: ПІБ у різних аркушах - у різних
колонках."""

import re
import zipfile
from datetime import date, datetime, timedelta

from openpyxl.utils.exceptions import InvalidFileException

from constants import ADDON_IMPLAUSIBLE_FUTURE_DAYS, ADDON_PPP_KIND
from content.addon_reader import is_book61_workbook
from content.excel_compat import load_workbook
from content.oblik_timesheet import normalize_name

# Роль аркуша -> частини назви (верхній регістр). Перші чотири мають бути в
# книзі всі (_REQUIRED_ROLES): без будь-якого з них книга - не ОБЛІК ППП
# ("не розпізнано" видно в консолі), а не тихо вимкнена частина звірки.
_ROLE_SHEETS = (
    ("szch", ("СЗЧ",)),
    ("discipline", ("СТЯГН",)),
    ("missing", ("ЗНИКЛ",)),
    ("injury", ("ТРАВМ", "ТРАМИ", "ПОРАН")),
    ("misc", ("РІЗНЕ",)),
)
_REQUIRED_ROLES = ("szch", "discipline", "missing", "injury")
# На аркуші "РІЗНЕ" у колонці ПІБ - речення з ПІБ у будь-якому відмінку
# ("керування ... старшим матросом ПЕРШИМ Першим Першовичем").
_FREE_TEXT_ROLES = ("misc",)

_PIB_HEADER = "прізвище, ім'я, по батькові військовослужбовця"
_RETURN_HEADER = "поверн"
_EVENT_INFO_HEADER = "інформація про под"
_HEADER_SEARCH_ROWS = 3
_EMPTY_ROWS_TO_STOP = 200
_EARLIEST_YEAR = 2022

_DATE_RE = re.compile(r"(?<!\d)(\d{1,2})\.(\d{1,2})\.(\d{4})(?!\d)")
_WORD_RE = re.compile(r"[^\W\d_]+(?:'[^\W\d_]+)*")

# Слова (нижній регістр, апостроф - "'"), за якими рядок - подія правила.
_ALCOHOL_WORDS = ("алкогол", "спиртн", "сп'ян", "нетверез", "наркот", "психотроп", "задув")
_ARREST_WORDS = ("арешт", "під варт", "гауптвахт")
_COMBAT_WORDS = ("поран", "бойов")
_NOT_CONFIRMED_WORDS = ("не підтверд",)
_ALCOHOL_ROLES = ("discipline", "misc")

# Правило -> що запис підтверджує (колонка "Статус" таблиці ПІБ звіту).
RULE_STATUSES = {"alcohol": "Задув.", "arrest": "Аршт", "szch": "СЗЧ", "missing": "БЗ", "combat": "БПШП/ВПБП"}


def _norm(value):
    """Текст для пошуку слів: нижній регістр, один вид апострофа, без зайвих пробілів."""
    if value is None:
        return ""
    return " ".join(str(value).replace("’", "'").replace("ʼ", "'").split()).lower()


def _role(sheet_name):
    upper = sheet_name.upper()
    return next((role for role, parts in _ROLE_SHEETS if any(part in upper for part in parts)), None)


def _is_blank(value):
    return value is None or (isinstance(value, str) and not value.strip())


def _header(values):
    """Нормалізовані заголовки рядка values, якщо серед них є ПІБ, інакше None."""
    headers = [_norm(value) for value in values]
    return headers if _PIB_HEADER in headers else None


def _sheet_rows(ws):
    """(заголовки, [(номер рядка, значення)]) аркуша ws: заголовки - рядок з
    ПІБ серед перших _HEADER_SEARCH_ROWS (немає - (None, [])), дані - до
    _EMPTY_ROWS_TO_STOP порожніх рядків поспіль."""
    headers, rows, empty = None, [], 0
    for number, values in enumerate(ws.iter_rows(values_only=True), start=1):
        if headers is None:
            if number > _HEADER_SEARCH_ROWS:
                break
            headers = _header(values)
            continue
        if all(_is_blank(value) for value in values):
            empty += 1
            if empty >= _EMPTY_ROWS_TO_STOP:
                break
            continue
        empty = 0
        rows.append((number, values))
    return headers, rows if headers is not None else []


def _has_pib_header(ws):
    return any(_header(values) for values in ws.iter_rows(max_row=_HEADER_SEARCH_ROWS, values_only=True))


def _open(path):
    """Книга path лише для читання (потоково) або None - це не книга Excel."""
    try:
        return load_workbook(path, read_only=True, data_only=True)
    except (InvalidFileException, zipfile.BadZipFile, KeyError, OSError):
        return None


def is_ppp_book(path):
    """Чи path - книга ОБЛІК ППП: не book61, і є аркуші всіх _REQUIRED_ROLES з
    заголовком ПІБ. Дешево (потоково, лише перші рядки аркушів) - тож
    generators/check_addon_mismatches.py питає це до звичайного відкриття."""
    wb = _open(path)
    if wb is None:
        return False
    try:
        if is_book61_workbook(wb):
            return False
        found = {_role(ws.title) for ws in wb.worksheets if _role(ws.title) in _REQUIRED_ROLES and _has_pib_header(ws)}
        return found >= set(_REQUIRED_ROLES)
    finally:
        wb.close()


def _dates(value, latest):
    """Правдоподібні дати клітинки: сама дата чи "д.м.рррр" у тексті."""
    if isinstance(value, datetime):
        found = [value.date()]
    elif isinstance(value, date):
        found = [value]
    elif isinstance(value, str):
        found = []
        for day, month, year in _DATE_RE.findall(value):
            try:
                found.append(date(int(year), int(month), int(day)))
            except ValueError:  # "29.70.2024"
                continue
    else:
        return []
    return [value for value in found if value.year >= _EARLIEST_YEAR and value <= latest]


def _contains(text, words):
    return any(word in text for word in words)


def _row_rules(role, row_text, info_text):
    """Правила, подією яких є рядок аркуша ролі role. info_text - колонка
    "Інформація про подію" (аркуш травм; немає колонки - весь рядок)."""
    rules = []
    if role in ("szch", "missing"):
        rules.append(role)
    if role == "injury" and _contains(info_text, _COMBAT_WORDS) and not _contains(info_text, _NOT_CONFIRMED_WORDS):
        rules.append("combat")
    if role in _ALCOHOL_ROLES and _contains(row_text, _ALCOHOL_WORDS):
        rules.append("alcohol")
    if _contains(row_text, _ARREST_WORDS):
        rules.append("arrest")
    return rules


def _sheet_records(sheet_name, role, headers, rows, source_file, latest):
    pib_index = headers.index(_PIB_HEADER)
    return_indexes = {index for index, header in enumerate(headers) if _RETURN_HEADER in header}
    info_indexes = [index for index, header in enumerate(headers) if header.startswith(_EVENT_INFO_HEADER)]
    records = []
    for number, values in rows:
        pib_raw = values[pib_index] if pib_index < len(values) else None
        if not isinstance(pib_raw, str) or not any(char.isalpha() for char in pib_raw):
            continue
        event_dates = [found for index, value in enumerate(values) if index not in return_indexes
                       for found in _dates(value, latest)]
        if not event_dates:
            continue
        start = min(event_dates)
        row_text = _norm(" ".join(str(value) for value in values if value is not None))
        info_text = (_norm(" ".join(str(values[index]) for index in info_indexes
                                    if index < len(values) and values[index] is not None))
                     if info_indexes else row_text)
        return_dates = [found for index in return_indexes if index < len(values)
                        for found in _dates(values[index], latest) if found >= start]
        free_text = role in _FREE_TEXT_ROLES or len(pib_raw.split()) > 3
        for rule in _row_rules(role, row_text, info_text):
            records.append({
                "pib_raw": pib_raw, "status": RULE_STATUSES[rule], "start_date": start,
                "end_date": min(return_dates) if return_dates and rule in ("szch", "missing") else None,
                "source_file": source_file, "source_sheet": sheet_name, "kind": ADDON_PPP_KIND, "ppp_rule": rule,
                "free_text": free_text, "row": number,
            })
    return records


def read_period_records(path, source_file, today=None):
    """Записи ОБЛІК ППП (по одному на правило рядка; рядок може бути подією
    кількох правил, напр. алкоголь і арешт): "pib_raw", "status" (що запис
    підтверджує - RULE_STATUSES), "start_date" (подія), "end_date" (повернення
    для szch/missing, інакше None), "source_file", "source_sheet", "kind"
    (ADDON_PPP_KIND), "ppp_rule", "free_text" (ПІБ - у реченні:
    roster_name_in_text), "row". source_file - ім'я файлу без розширення."""
    latest = (today or date.today()) + timedelta(days=ADDON_IMPLAUSIBLE_FUTURE_DAYS)
    wb = _open(path)
    if wb is None:
        return []
    records = []
    try:
        for ws in wb.worksheets:
            headers, rows = _sheet_rows(ws)
            if headers is not None:
                records.extend(_sheet_records(ws.title.strip(), _role(ws.title), headers, rows, source_file, latest))
    finally:
        wb.close()
    return records


def _same_stem(word, roster_word):
    """Чи word - відмінкова форма roster_word (обидва у верхньому регістрі):
    спільний початок щонайменше max(3, довжина - 2) літер, а для слів від 8
    літер - довжина - 3 ("ПЕРШОВИЧ" - "ПЕРШОВИЧЕМ", "ПЕРШИЙ" - "ПЕРШИМ")."""
    need = max(3, len(roster_word) - (3 if len(roster_word) >= 8 else 2))
    common = 0
    for left, right in zip(word, roster_word):
        if left != right:
            break
        common += 1
    return common >= need


def _name_words(text):
    return [word.upper() for word in _WORD_RE.findall(_norm(text))]


def roster_name_in_text(text, roster_names):
    """ПІБ з roster_names (Табель), яке є в реченні text у будь-якому відмінку:
    три слова поспіль, кожне - форма слова ПІБ (_same_stem), у тому самому
    порядку. Такий ПІБ має бути рівно один (два різні люди в реченні - не
    видно, про кого подія), інакше None."""
    words = _name_words(text)
    found = {}
    for name in roster_names:
        parts = _name_words(name)
        if len(parts) != 3:
            continue
        if any(all(_same_stem(words[start + offset], parts[offset]) for offset in range(3))
               for start in range(len(words) - 2)):
            found.setdefault(normalize_name(name), name)
    return next(iter(found.values())) if len(found) == 1 else None
