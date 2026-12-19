"""Відомості РОП-ВОП підрозділів (resources/schedule_unit/ДД.ММ.РРРР) проти
аркуша ТАБЕЛЬ їхніх файлів БЧС (resources/information_unit) - за місяць, в
обидва боки (рішення користувача 15.12.2026):

- відомість -> ТАБЕЛЬ: "роп" - у ТАБЕЛІ 70; "воп" і його псевдоніми
  SCHEDULE_VOP_ALIASES ("тмп", "тот") - 170;
- ТАБЕЛЬ -> відомість: 70 чи 170 там, де у відомості порожньо чи "х", і люди
  файлу БЧС підрозділу з 70/170, яких у відомості немає зовсім.

Дні - з 1-го по останній заповнений день відомості, але не далі обраної
дати. ТАБЕЛЬ береться з файлу БЧС того самого підрозділу; якщо такого немає -
з будь-якого (тоді видно назву файлу). Нечитані клітинки скану - сірі "?",
не розбіжність. Людина відомості, якої немає ні в ОБЛІК, ні в БЧС, - окремим
списком, не по днях.

Підрозділ без відомості не показується: немає відомості - отже, ніхто з
підрозділу не на РОП/ВОП/ТОТ/ТМП (пояснення користувача 15.12.2026).

Дні людини з таблиці "Ігнорування розбіжностей" НАЛАШТУВАННЯ.xlsx (звірка
"Відомості підрозділів", constants.UNIT_SCHEDULES_IGNORE_LIST) не звіряються:
сірі, як нечитані; не лишилось розбіжностей - людини на аркуші немає.

Результат - аркуш "Відомості підрозділів" спільного mis_match.xlsx."""

import calendar
import os
from dataclasses import dataclass, field
from datetime import date

from openpyxl.styles import Font

from constants import SCHEDULE_VOP_ALIASES
from content.bchs_subdivisions import file_subdivision
from content.information_unit_reader import read_information_unit_snapshot
from content.mismatch_workbook import (
    UNIT_SCHEDULES_SHEET_TITLE,
    drop_own_sheets,
    open_report_book,
    owns_title,
    save_report_book,
)
from content.ocr_engine import fold_word
from content.unit_check_sheet import (
    BOLD_FONT,
    BORDER,
    CENTER,
    FONT,
    HEADER_ALIGNMENT,
    HEADER_FILL,
    HEADER_FONT,
    LEFT,
    MATCH_FILL,
    MISMATCH_FILL,
    NOT_COMPARED_FILL,
    WARNING_FILL,
    set_widths,
    write_title,
)
from content.unit_documents import SCAN_METHOD, merge_people, snapshot_people
from content.unit_report_checker import date_folder, ignored_periods
from content.unit_schedule_reader import UNIT_FROM_FILE_NAME, read_unit_schedule, schedule_files
from utils.progress_line import read_with_progress

ROP_VALUE = "70"
VOP_VALUE = "170"
MISMATCH = "розбіжність"
MISSING_IN_BCHS = "немає в БЧС"
MISSING_IN_SCHEDULE = "немає у відомості"
_UNKNOWN_UNIT = "не визначено"
_MONTH_NAMES = ("", "січень", "лютий", "березень", "квітень", "травень", "червень", "липень", "серпень",
                "вересень", "жовтень", "листопад", "грудень")
_MONTH_GENITIVE = ("", "січня", "лютого", "березня", "квітня", "травня", "червня", "липня", "серпня",
                   "вересня", "жовтня", "листопада", "грудня")


@dataclass
class ScheduleRow:
    """Людина з розбіжностями: значення відомості й ТАБЕЛЯ по днях."""
    unit: str
    file: str
    kind: str
    rank: str
    pib: str
    schedule_values: dict
    bchs_values: dict
    bad_days: set
    unreadable_days: set
    bchs_file: str
    source: str
    month: int = 0
    ignored_days: set = field(default_factory=set)  # не звіряються (НАЛАШТУВАННЯ.xlsx)


@dataclass
class UnitScheduleCheck:
    day: object
    schedules: list = field(default_factory=list)
    summary: list = field(default_factory=list)
    rows: list = field(default_factory=list)
    outsiders: list = field(default_factory=list)
    manual: list = field(default_factory=list)
    unread: list = field(default_factory=list)
    max_day: int = 0
    error: str = ""
    no_files: bool = False


def _value_text(value):
    """70, 70.0 і "70" - те саме значення ТАБЕЛЯ."""
    if value is None:
        return ""
    return str(value).strip().removesuffix(".0")


def expected_value(mark):
    """Що має стояти в ТАБЕЛІ за позначкою відомості: "70", "170" чи None
    (порожньо, "х" чи інша позначка - не РОП/ВОП)."""
    if mark == "роп":
        return ROP_VALUE
    if mark in SCHEDULE_VOP_ALIASES:
        return VOP_VALUE
    return None


def _folded_name(pib):
    return " ".join(fold_word(word) for word in str(pib or "").split())


def _target_month(schedule, day):
    """(рік, місяць) відомості: з заголовка, інакше місяць обраної дати."""
    if schedule.month is None:
        return day.year, day.month
    year, month = schedule.month
    if year is None:
        year = day.year if month <= day.month else day.year - 1
    return year, month


class _Tabel:
    """Записи ТАБЕЛЬ файлів БЧС за один місяць: {key: {день: [SnapshotEntry]}}."""

    def __init__(self, snapshot, year, month):
        self.by_key = {}
        self.folded = {}
        for (key, when), entries in snapshot.items():
            if when.year != year or when.month != month:
                continue
            for entry in entries:
                if entry.sheet is None:
                    continue
                self.by_key.setdefault(key, {}).setdefault(when.day, []).append(entry)
                self.folded.setdefault(_folded_name(entry.pib_raw), key)

    def resolve(self, key, pib):
        """Ключ людини в ТАБЕЛІ: точний чи з тими самими літерами після fold
        (і/и, ї/й, апостроф) - чи None."""
        if key in self.by_key:
            return key
        return self.folded.get(_folded_name(pib))

    def files_of(self, unit):
        return sorted({entry.file_name for days in self.by_key.values() for entries in days.values()
                       for entry in entries if file_subdivision(entry.file_name) == unit})

    def value(self, key, day, files):
        """(значення, файл) за день: спершу з файлів files, інакше з будь-якого."""
        entries = self.by_key.get(key, {}).get(day, [])
        preferred = [entry for entry in entries if entry.file_name in files] or entries
        if not preferred:
            return "", ""
        return _value_text(preferred[0].value), preferred[0].file_name

    def person(self, key, files):
        for entries in self.by_key.get(key, {}).values():
            for entry in entries:
                if entry.file_name in files:
                    return entry
        return None


def _skipped_days(pib, year, month, limit, ignore):
    """Дні 1..limit місяця, у які людину pib не звіряти (ignore -
    constants.UNIT_SCHEDULES_IGNORE_LIST)."""
    periods = ignored_periods(pib, ignore)
    if not periods:
        return set()
    return {day for day in range(1, limit + 1)
            if any(start <= date(year, month, day) <= end for start, end in periods)}


def _shown_skipped(skip, schedule_values, bchs_values):
    """Пропущені дні, у яких є що показати сірим (порожні - без заливки)."""
    return {day for day in skip if schedule_values.get(day) or bchs_values.get(day)}


def _compare_person(schedule, key, pib, rank, tabel, tabel_key, files, limit, unit, month, skip=frozenset()):
    schedule_values, bchs_values, bad, unreadable = {}, {}, set(), set()
    bchs_file = ""
    for day in range(1, limit + 1):
        mark = schedule.marks.get((key, day))
        if (key, day) in schedule.unreadable:
            schedule_values[day] = "?"
            unreadable.add(day)
        elif mark:
            schedule_values[day] = mark
        value, file_name = tabel.value(tabel_key, day, files) if tabel_key else ("", "")
        if value:
            bchs_values[day] = value
            bchs_file = bchs_file or file_name
        if day in unreadable or day in skip:
            continue
        expected = expected_value(mark)
        if expected is not None and value != expected:
            bad.add(day)
        elif expected is None and value in (ROP_VALUE, VOP_VALUE):
            bad.add(day)
    if not bad:
        return None
    return ScheduleRow(unit=unit, file=schedule.file_name, kind=MISMATCH, rank=rank, pib=pib,
                       schedule_values=schedule_values, bchs_values=bchs_values, bad_days=bad,
                       unreadable_days=unreadable, bchs_file=bchs_file,
                       source="скан" if schedule.method == SCAN_METHOD else "текст", month=month,
                       ignored_days=_shown_skipped(skip, schedule_values, bchs_values))


def _known_rank(key, tabel_key, roster_by_key, tabel, files):
    """Звання людини, якщо у відомості його немає: з ОБЛІК, інакше з БЧС."""
    person = roster_by_key.get(key)
    if person is not None and person.rank:
        return str(person.rank)
    entry = tabel.person(tabel_key, files) if tabel_key else None
    return str(entry.zvannya or "") if entry is not None else ""


def _check_schedule(check, schedule, tabel, roster_by_key, limit, year, month, ignore=()):
    unit = schedule.unit or _UNKNOWN_UNIT
    files = tabel.files_of(schedule.unit) if schedule.unit else []
    source = "скан" if schedule.method == SCAN_METHOD else "текст"
    seen = set()
    mismatched_people = 0
    for key, person in schedule.people.items():
        pib = person["pib"]
        tabel_key = tabel.resolve(key, pib)
        rank = person.get("rank") or _known_rank(key, tabel_key, roster_by_key, tabel, files)
        if tabel_key:
            seen.add(tabel_key)
        skip = _skipped_days(pib, year, month, limit, ignore)
        marked = [day for day in range(1, limit + 1) if expected_value(schedule.marks.get((key, day)))]
        if tabel_key is None:
            if key not in roster_by_key:
                if not skip:
                    check.outsiders.append({"unit": unit, "file": schedule.file_name, "pib": pib, "marks": len(marked)})
                continue
            if not set(marked) - skip:
                continue
            values = {day: schedule.marks[(key, day)] for day in marked}
            check.rows.append(ScheduleRow(unit=unit, file=schedule.file_name, kind=MISSING_IN_BCHS, rank=rank,
                                          pib=pib, schedule_values=values, bchs_values={},
                                          bad_days=set(marked) - skip, unreadable_days=set(), bchs_file="",
                                          source=source, month=month, ignored_days=_shown_skipped(skip, values, {})))
            mismatched_people += 1
            continue
        row = _compare_person(schedule, key, pib, rank, tabel, tabel_key, files, limit, unit, month, skip)
        if row is not None:
            check.rows.append(row)
            mismatched_people += 1

    # ТАБЕЛЬ -> відомість: люди файлу БЧС підрозділу з 70/170, яких у
    # відомості немає. Лише коли файл БЧС підрозділу знайдено - інакше це
    # були б люди всіх підрозділів.
    for tabel_key in sorted(tabel.by_key):
        if tabel_key in seen or not files:
            continue
        values = {}
        for day in range(1, limit + 1):
            value, _file = tabel.value(tabel_key, day, files)
            if value in (ROP_VALUE, VOP_VALUE) and _file in files:
                values[day] = value
        if not values:
            continue
        entry = tabel.person(tabel_key, files)
        pib = str(entry.pib_raw) if entry else tabel_key
        skip = _skipped_days(pib, year, month, limit, ignore)
        if not set(values) - skip:
            continue
        check.rows.append(ScheduleRow(unit=unit, file=schedule.file_name, kind=MISSING_IN_SCHEDULE,
                                      rank=str(entry.zvannya or "") if entry else "",
                                      pib=pib, schedule_values={},
                                      bchs_values=values, bad_days=set(values) - skip, unreadable_days=set(),
                                      bchs_file=entry.file_name if entry else "", source=source,
                                      month=month, ignored_days=_shown_skipped(skip, {}, values)))
        mismatched_people += 1
    return files, mismatched_people


def check_unit_schedules(day, schedule_unit_root, information_unit_dir, roster, cache_dir=None, snapshot=None,
                         progress=None, ignore=()):
    """Звіряє відомості підрозділів за day з ТАБЕЛЬ файлів БЧС. roster - люди
    ОБЛІК (unit_documents.roster_people). snapshot - уже прочитані файли БЧС
    (read_information_unit_snapshot), щоб не читати вдруге; None - прочитати
    з information_unit_dir. progress(прочитано, усього, скільки ще секунд чи
    None) - для utils/progress_line.ProgressLine. ignore - чиї дні не звіряти
    (constants.UNIT_SCHEDULES_IGNORE_LIST: (ПІБ, початок, кінець)). Повертає
    UnitScheduleCheck."""
    check = UnitScheduleCheck(day)
    folder = date_folder(schedule_unit_root, day)
    files = schedule_files(folder)
    if not files:
        check.error = f"Немає відомостей підрозділів за {day:%d.%m.%Y} ({folder})."
        check.no_files = True
        return check
    if snapshot is None:
        snapshot, _skipped = read_information_unit_snapshot(information_unit_dir)
    if not any(entry.sheet is not None for entries in snapshot.values() for entry in entries):
        check.error = (f"У {information_unit_dir} немає файлів БЧС з аркушем ТАБЕЛЬ - відомості підрозділів "
                       "не звірено.")
        return check

    bchs_people = snapshot_people(snapshot)
    roster_by_key = {person.key: person for person in roster}
    units_by_key = {person.key: person.unit for person in merge_people(roster, bchs_people) if person.unit}
    for path in read_with_progress(files, progress):
        unit = file_subdivision(os.path.basename(path))
        own = [person for person in bchs_people if unit and person.unit == unit]
        people = merge_people(own, roster, bchs_people)
        check.schedules.append(read_unit_schedule(path, people, cache_dir=cache_dir, units_by_key=units_by_key))

    for schedule in check.schedules:
        unit = schedule.unit or _UNKNOWN_UNIT
        for text in schedule.manual_rows:
            check.manual.append({"unit": unit, "file": schedule.file_name, "text": text})
        if not schedule.is_read:
            check.unread.append({"unit": unit, "file": schedule.file_name, "reason": schedule.reason or "не прочитано"})
            check.summary.append(_summary_row(schedule, "", 0, None, ""))
            continue
        year, month = _target_month(schedule, day)
        tabel = _Tabel(snapshot, year, month)
        if not tabel.by_key:
            check.unread.append({"unit": unit, "file": schedule.file_name,
                                 "reason": f"у ТАБЕЛІ файлів БЧС немає місяця {_MONTH_NAMES[month]} {year}"})
            check.summary.append(_summary_row(schedule, f"{_MONTH_NAMES[month]} {year}", 0, None, ""))
            continue
        month_end = calendar.monthrange(year, month)[1]
        limit = min(day.day if (year, month) == (day.year, day.month) else month_end, schedule.last_day)
        check.max_day = max(check.max_day, limit)
        files, mismatched = _check_schedule(check, schedule, tabel, roster_by_key, limit, year, month, ignore)
        bchs = ", ".join(files) if files else "файлу БЧС підрозділу немає - з усіх файлів"
        check.summary.append(_summary_row(schedule, f"{_MONTH_NAMES[month]} {year}", limit, mismatched, bchs))
    return check


def _summary_row(schedule, month_text, limit, mismatched, bchs):
    unit = schedule.unit or _UNKNOWN_UNIT
    if schedule.unit and schedule.unit_source and schedule.unit_source != UNIT_FROM_FILE_NAME:
        unit = f"{schedule.unit} ({schedule.unit_source})"
    return [unit, schedule.file_name, schedule.method or "не прочитано", month_text,
            f"1-{limit}" if limit else "", len(schedule.people), len(schedule.unreadable),
            mismatched if mismatched is not None else "", bchs]


# ---------------------------------------------------------------- пояснення


def days_text(days, month):
    """"4 грудня", "1–3 грудня", "1–3, 5 грудня": дні підряд - проміжком."""
    days = sorted(days)
    parts, start = [], None
    for index, day in enumerate(days):
        if start is None:
            start = day
        if index + 1 < len(days) and days[index + 1] == day + 1:
            continue
        parts.append(str(start) if start == day else f"{start}–{day}")
        start = None
    month_text = f" {_MONTH_GENITIVE[month]}" if 1 <= month <= 12 else ""
    return ", ".join(parts) + month_text


def _kind_of_value(value):
    return "РОП" if value == ROP_VALUE else "ВОП"


def _day_problem(item, day):
    """Опис розбіжності одного дня (без дати) - дні з тим самим описом
    пояснення об'єднує в один рядок."""
    mark = item.schedule_values.get(day) or ""
    value = item.bchs_values.get(day) or ""
    if item.kind == MISSING_IN_BCHS:
        return f"«{mark}» у відомості"
    if item.kind == MISSING_IN_SCHEDULE:
        return f"у БЧС {value} ({_kind_of_value(value)})"
    expected = expected_value(mark)
    if expected is not None:
        return f"«{mark}» у відомості, а в БЧС {value or 'порожньо'} замість {expected}"
    in_schedule = f"«{mark}»" if mark else "порожньо"
    return f"у БЧС {value} ({_kind_of_value(value)}), а у відомості {in_schedule}"


def _problems(item):
    """Що не так і в які дні (без нечитаних і пропущених днів)."""
    lines = []
    if item.kind == MISSING_IN_BCHS:
        lines.append("Немає в жодному файлі БЧС (ТАБЕЛЬ), а у відомості РОП/ВОП:")
    elif item.kind == MISSING_IN_SCHEDULE:
        lines.append("Немає у відомості підрозділу, а в БЧС РОП/ВОП:")
    groups = {}
    for day in sorted(item.bad_days):
        groups.setdefault(_day_problem(item, day), []).append(day)
    return lines + [f"{days_text(days, item.month)}: {problem}" for problem, days in groups.items()]


def describe(item):
    """У чому розбіжність людини - рядки тексту для аркуша: що не так і в які
    дні, напр. "4 грудня: «воп» у відомості, а в БЧС 100 замість 170"."""
    lines = _problems(item)
    if item.unreadable_days:
        lines.append(f"{days_text(item.unreadable_days, item.month)}: на скані не прочитано - не звірено")
    if item.ignored_days:
        lines.append(f"{days_text(item.ignored_days, item.month)}: не звірено - так у НАЛАШТУВАННЯ.xlsx "
                     "(«Ігнорування розбіжностей»)")
    return lines


# ---------------------------------------------------------------- аркуш
#
# Колонки: A - підрозділ, B - звання, C - ПІБ, D - у чому розбіжність, E -
# джерело рядка (відомість / БЧС), далі - дні. Людина - блок із двох рядків
# (угорі відомість, унизу БЧС); підрозділ, звання, ПІБ і пояснення - в
# об'єднаних клітинках. День без розбіжності - одна зелена клітинка на обидва
# рядки (угорі значення відомості, унизу - БЧС), з розбіжністю - дві червоні.
# Таблиці під розбіжностями розкладено по тих самих колонках (широкі поля -
# в об'єднаних клітинках).

_UNIT_COL, _RANK_COL, _PIB_COL, _TEXT_COL, _SOURCE_COL = 1, 2, 3, 4, 5
_FIRST_DAY_COL = 6
_WIDTHS = {_UNIT_COL: 14, _RANK_COL: 14, _PIB_COL: 30, _TEXT_COL: 42, _SOURCE_COL: 12}
_DAY_WIDTH = 7
# Таблиці під розбіжностями сягають колонки R - стільки колонок-днів мають
# ширину дня, навіть якщо днів менше.
_MIN_DAY_COLUMNS = 13
_LINE_HEIGHT = 15.75  # Times New Roman 12
_ROW_PADDING = 3  # пт - щоб блоки людей не зливалися
_MATCH_SEPARATOR = "\n"
DAY_FONT = Font(name="Times New Roman", size=11)
DAY_BOLD_FONT = Font(name="Times New Roman", size=11, bold=True)

_MISMATCH_HEADERS = ["Підрозділ", "Звання", "ПІБ", "У чому розбіжність", "Джерело"]
# (заголовок, скільки колонок займає)
_SUMMARY_COLUMNS = [("Підрозділ", 1), ("Файл відомості", 2), ("ТАБЕЛЬ з файлу БЧС", 1), ("Прочитано", 1),
                    ("Місяць, дні", 4), ("Людей у відомості", 3), ("З розбіжностями", 3),
                    ("Нечитаних клітинок скану", 3)]


def _lines_needed(text, width):
    """Скільки рядків займе текст у клітинці ширини width (з переносом;
    оцінка із запасом - Times New Roman 12 трохи ширший за одиницю ширини)."""
    chars = max(1, int(width) - 1)
    return sum(max(1, -(-len(part) // chars)) for part in str(text or "").split("\n"))


def _style(cell, font=FONT, alignment=LEFT, fill=None):
    cell.font, cell.alignment, cell.border = font, alignment, BORDER
    if fill is not None:
        cell.fill = fill


def _merged(ws, top, left, bottom, right, value, font=FONT, alignment=LEFT, fill=None):
    """Значення в об'єднаних клітинках; межі - у кожної клітинки діапазону."""
    for row in range(top, bottom + 1):
        for col in range(left, right + 1):
            _style(ws.cell(row=row, column=col), font, alignment, fill)
    cell = ws.cell(row=top, column=left, value=value)
    if (top, left) != (bottom, right):
        ws.merge_cells(start_row=top, start_column=left, end_row=bottom, end_column=right)
    return cell


def _bchs_label(item):
    """Унизу блоку: "БЧС"; якщо ТАБЕЛЬ узято з файлу іншого підрозділу - і
    назва файлу."""
    if item.bchs_file and file_subdivision(item.bchs_file) != item.unit:
        return f"БЧС ({item.bchs_file})"
    return "БЧС"


def _write_person(ws, top, item, days):
    bottom = top + 1
    text = "\n".join(describe(item))
    _merged(ws, top, _RANK_COL, bottom, _RANK_COL, item.rank)
    _merged(ws, top, _PIB_COL, bottom, _PIB_COL, item.pib, font=BOLD_FONT)
    _merged(ws, top, _TEXT_COL, bottom, _TEXT_COL, text, fill=MISMATCH_FILL)
    schedule_label = "Відомість (скан)" if item.source == "скан" else "Відомість"
    _style(ws.cell(row=top, column=_SOURCE_COL, value=schedule_label))
    _style(ws.cell(row=bottom, column=_SOURCE_COL, value=_bchs_label(item)))
    for offset, day in enumerate(days):
        col = _FIRST_DAY_COL + offset
        upper, lower = item.schedule_values.get(day) or "", item.bchs_values.get(day) or ""
        if day in item.unreadable_days or day in item.ignored_days:
            _style(ws.cell(row=top, column=col, value=upper or None), DAY_FONT, CENTER, NOT_COMPARED_FILL)
            _style(ws.cell(row=bottom, column=col, value=lower or None), DAY_FONT, CENTER, NOT_COMPARED_FILL)
        elif day in item.bad_days:
            _style(ws.cell(row=top, column=col, value=upper or None), DAY_BOLD_FONT, CENTER, MISMATCH_FILL)
            _style(ws.cell(row=bottom, column=col, value=lower or None), DAY_BOLD_FONT, CENTER, MISMATCH_FILL)
        else:
            value = f"{upper}{_MATCH_SEPARATOR}{lower}" if upper or lower else None
            _merged(ws, top, col, bottom, col, value, DAY_FONT, CENTER, MATCH_FILL if value else None)
    # Висота блоку - під пояснення, ПІБ і звання, порівну на обидва рядки
    # (Excel сам не підбирає висоту об'єднаних клітинок).
    lines = max(_lines_needed(text, _WIDTHS[_TEXT_COL]), _lines_needed(item.pib, _WIDTHS[_PIB_COL]),
                _lines_needed(item.rank, _WIDTHS[_RANK_COL]), 2)
    lower_lines = max(_lines_needed(_bchs_label(item), _WIDTHS[_SOURCE_COL]), lines // 2)
    ws.row_dimensions[top].height = max(1, lines - lower_lines) * _LINE_HEIGHT + _ROW_PADDING
    ws.row_dimensions[bottom].height = lower_lines * _LINE_HEIGHT + _ROW_PADDING
    return bottom + 1


def _write_mismatches(ws, row, check):
    """Таблиця розбіжностей; повертає (рядок шапки, наступний вільний рядок)."""
    days = list(range(1, check.max_day + 1))
    header_row = row
    for col, header in enumerate(_MISMATCH_HEADERS + [str(day) for day in days], start=1):
        _style(ws.cell(row=row, column=col, value=header), HEADER_FONT, HEADER_ALIGNMENT, HEADER_FILL)
    row += 1
    start = row
    items = sorted(check.rows, key=lambda item: item.unit)  # люди підрозділу - разом, у порядку відомості
    for index, item in enumerate(items):
        row = _write_person(ws, row, item, days)
        last_of_unit = index + 1 == len(items) or items[index + 1].unit != item.unit
        if last_of_unit:
            _merged(ws, start, _UNIT_COL, row - 1, _UNIT_COL, item.unit, font=BOLD_FONT, alignment=CENTER)
            start = row
    return header_row, row + 1


def _write_legend(ws, row):
    legend = [(_UNIT_COL, _RANK_COL, "збігається", MATCH_FILL),
              (_PIB_COL, _TEXT_COL, "розбіжність: угорі - відомість, унизу - БЧС (ТАБЕЛЬ)", MISMATCH_FILL),
              (_SOURCE_COL, _FIRST_DAY_COL + 3, "не звірено: ? - скан не прочитано", NOT_COMPARED_FILL)]
    for left, right, text, fill in legend:
        _merged(ws, row, left, row, right, text, alignment=CENTER, fill=fill)
    return row + 1


def _write_spanned(ws, row, columns, rows, fill=None):
    """Таблиця, де кожна колонка columns ((заголовок, ширина в колонках
    аркуша)) займає кілька колонок аркуша. fill(номер колонки, значення) -
    заливка. Повертає номер рядка після таблиці й порожнього рядка."""
    col, lines = 1, 1
    for header, span in columns:
        _merged(ws, row, col, row, col + span - 1, header, HEADER_FONT, HEADER_ALIGNMENT, HEADER_FILL)
        lines = max(lines, _lines_needed(header, sum(_WIDTHS.get(c, _DAY_WIDTH) for c in range(col, col + span))))
        col += span
    ws.row_dimensions[row].height = lines * _LINE_HEIGHT
    for offset, values in enumerate(rows, start=1):
        col, lines = 1, 1
        for index, ((_header, span), value) in enumerate(zip(columns, values)):
            chosen = fill(index, value) if fill else None
            alignment = CENTER if isinstance(value, int) else LEFT
            _merged(ws, row + offset, col, row + offset, col + span - 1, value, alignment=alignment, fill=chosen)
            width = sum(_WIDTHS.get(c, _DAY_WIDTH) for c in range(col, col + span))
            lines = max(lines, _lines_needed(value, width))
            col += span
        ws.row_dimensions[row + offset].height = lines * _LINE_HEIGHT
    return row + len(rows) + 2


def _summary_values(summary_row):
    unit, file_name, method, month_text, days, people, unreadable, mismatched, bchs = summary_row
    period = ", ".join(part for part in (month_text, f"дні {days}" if days else "") if part)
    return [unit, file_name, bchs, method, period, people, mismatched, unreadable]


def _summary_fill(index, value):
    if index == 3 and value == "не прочитано":
        return NOT_COMPARED_FILL
    if index == 6 and value != "":
        return MISMATCH_FILL if value else MATCH_FILL
    if index == 7 and value:
        return NOT_COMPARED_FILL
    return None


def write_unit_schedules_sheet(check, output_path, show_outsiders=True):
    """Аркуш "Відомості підрозділів" у output_path (mis_match.xlsx), лише
    якщо є розбіжності (прохання користувача 18.12.2026); інакше старий
    аркуш прибирається і повертається None. show_outsiders - чи показувати
    список "Немає ні в ОБЛІК, ні в БЧС" (питання в терміналі, index.py)."""
    owns = owns_title(UNIT_SCHEDULES_SHEET_TITLE)
    if not check.rows:
        return drop_own_sheets(output_path, owns)
    wb = open_report_book(output_path, owns)
    ws = wb.create_sheet(UNIT_SCHEDULES_SHEET_TITLE)
    row = write_title(ws, 1, f"Відомості РОП-ВОП підрозділів станом на {check.day:%d.%m.%Y} проти ТАБЕЛЬ файлів "
                             "БЧС (роп = 70; воп, тмп, тот = 170)")
    freeze = "A2"
    if check.rows:
        row = _write_legend(ws, row)
        header_row, row = _write_mismatches(ws, row, check)
        # Шапка й колонки до "Джерело" лишаються на місці під час прокрутки.
        freeze = ws.cell(row=header_row + 1, column=_FIRST_DAY_COL).coordinate
    row = write_title(ws, row, "Файли відомостей")
    row = _write_spanned(ws, row, _SUMMARY_COLUMNS, [_summary_values(item) for item in check.summary],
                         fill=_summary_fill)
    if check.outsiders and show_outsiders:
        row = write_title(ws, row, "Немає ні в ОБЛІК, ні в БЧС")
        row = _write_spanned(ws, row, [("Підрозділ", 1), ("ПІБ", 2), ("Файл відомості", 1),
                                       ("Днів РОП/ВОП у відомості", 1)],
                             [[item["unit"], item["pib"], item["file"], item["marks"]] for item in check.outsiders],
                             fill=lambda index, _value: WARNING_FILL if index == 1 else None)
    if check.manual:
        row = write_title(ws, row, "Перевірте вручну: рядки скану з позначками, де людину не впізнано")
        row = _write_spanned(ws, row, [("Підрозділ", 1), ("Файл відомості", 2), ("Розпізнаний текст рядка", 1)],
                             [[item["unit"], item["file"], item["text"]] for item in check.manual],
                             fill=lambda index, _value: WARNING_FILL if index == 2 else None)
    if check.unread:
        row = write_title(ws, row, "Не перевірено")
        row = _write_spanned(ws, row, [("Підрозділ", 1), ("Файл відомості", 2), ("Причина", 1)],
                             [[item["unit"], item["file"], item["reason"]] for item in check.unread])
    widths = [_WIDTHS[col] for col in sorted(_WIDTHS)]
    set_widths(ws, widths + [_DAY_WIDTH] * max(check.max_day, _MIN_DAY_COLUMNS))
    ws.freeze_panes = freeze
    return save_report_book(wb, output_path)


# ---------------------------------------------------------------- повідомлення командирам

MESSAGE_HEADER = ("Командири підрозділів нижчевказаних перевірте відомості РОП/ВОП (звірено з ТАБЕЛЕМ файлів БЧС "
                  "по {day:%d.%m.%Y}):")
OUTSIDER_ISSUE = "немає ні в ОБЛІК, ні у файлах БЧС - перевірте ПІБ"


def _message_issues(item):
    lines = _problems(item)
    return [lines[0][:1].lower() + lines[0][1:], *lines[1:]] if lines else []


def message_entries(check, with_outsiders=False):
    """Записи повідомлення командирам (content/commander_message.py):
    розбіжності відомостей з ТАБЕЛЕМ, відомості, які не вдалося перевірити, і,
    якщо with_outsiders (відповідь у терміналі), люди, яких немає ні в ОБЛІК,
    ні в БЧС (прохання користувача 18.12.2026). Нечитані клітинки скану й дні
    з "Ігнорування розбіжностей" командирам не пишуться."""
    entries = [(item.unit, item.pib, _message_issues(item)) for item in check.rows]
    entries += [(item["unit"], f"відомість «{item['file']}»", [f"не перевірено: {item['reason']}"])
                for item in check.unread]
    if with_outsiders:
        entries += [(item["unit"], item["pib"], [OUTSIDER_ISSUE]) for item in check.outsiders]
    return entries
