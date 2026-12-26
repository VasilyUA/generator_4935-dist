"""Відомості РОП-ВОП підрозділів (resources/schedule_unit/ДД.ММ.РРРР) проти
аркуша ТАБЕЛЬ їхніх файлів БЧС (resources/information_unit) - за один день,
обрану дату, в обидва боки (рішення користувача 15.12.2026):

- відомість -> ТАБЕЛЬ: "роп" - у ТАБЕЛІ 70; "воп" і його псевдоніми
  SCHEDULE_VOP_ALIASES ("тмп", "тот") - 170;
- ТАБЕЛЬ -> відомість: 70 чи 170 там, де у відомості порожньо чи "х", і люди
  файлу БЧС підрозділу з 70/170, яких у відомості немає зовсім.

Лише обрана дата - рішення користувача 25.12.2026. Колись звірялись усі дні
місяця по неї, і вже відома розбіжність за 4-те верталась щодня до кінця
місяця: щоб її не бачити, людину доводилось вносити в "Ігнорування
розбіжностей". Відомість за цей день не заповнено, вона за інший місяць чи
ТАБЕЛЬ за цей день порожній - один запис "не перевірено" з причиною, а не
розбіжність у кожної людини.

ТАБЕЛЬ береться з файлу БЧС того самого підрозділу; якщо такого немає - з
будь-якого (тоді видно назву файлу). Нечитана клітинка скану - не
розбіжність, а рядок для ручної перевірки. Людина відомості з РОП/ВОП за цей
день, якої немає ні в ОБЛІК, ні в БЧС, - окремим списком.

Підрозділ без відомості не показується: немає відомості - отже, ніхто з
підрозділу не на РОП/ВОП/ТОТ/ТМП (пояснення користувача 15.12.2026).

Людина з таблиці "Ігнорування розбіжностей" НАЛАШТУВАННЯ.xlsx (звірка
"Відомості підрозділів", constants.UNIT_SCHEDULES_IGNORE_LIST) не звіряється,
якщо обрана дата - у її періоді.

Результат - аркуш "Відомості підрозділів" спільного mis_match.xlsx."""

import os
from dataclasses import dataclass, field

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
from content.oblik_timesheet import normalize_name
from content.report_pib_column import pib_column_width
from content.unit_check_sheet import (
    MATCH_FILL,
    MISMATCH_FILL,
    MUTED_FONT,
    NOT_COMPARED_FILL,
    WARNING_FILL,
    finish_sheet,
    one_day_hint,
    people_count,
    set_widths,
    write_heading,
    write_note,
    write_section,
    write_spanned,
    write_table,
)
from content.unit_documents import METHOD_LABELS, merge_people, snapshot_people
from content.unit_report_checker import date_folder, is_ignored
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


@dataclass
class ScheduleRow:
    """Розбіжність людини за обрану дату: mark - позначка відомості, value -
    значення ТАБЕЛЯ ("" - порожньо), bchs_file - звідки це значення."""
    unit: str
    file: str
    kind: str
    rank: str
    pib: str
    mark: str = ""
    value: str = ""
    bchs_file: str = ""
    source: str = ""


@dataclass
class UnitScheduleCheck:
    day: object
    schedules: list = field(default_factory=list)
    summary: list = field(default_factory=list)
    rows: list = field(default_factory=list)
    outsiders: list = field(default_factory=list)
    manual: list = field(default_factory=list)
    unread: list = field(default_factory=list)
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


def _other_month(schedule, day):
    """"листопад 2026", якщо в заголовку відомості інший місяць, ніж у day;
    None - той самий чи в заголовку його немає."""
    if schedule.month is None:
        return None
    year, month = schedule.month
    if year is None:
        year = day.year if month <= day.month else day.year - 1
    return None if (year, month) == (day.year, day.month) else f"{_MONTH_NAMES[month]} {year}"


class _Tabel:
    """ТАБЕЛЬ файлів БЧС за день day: of_day - {key: [SnapshotEntry]} цього
    дня. by_key - записи людини за весь місяць: людина з порожнім днем - не
    та, якої в БЧС немає."""

    def __init__(self, snapshot, day):
        self.by_key, self.of_day, self.folded = {}, {}, {}
        for (key, when), entries in snapshot.items():
            if (when.year, when.month) != (day.year, day.month):
                continue
            for entry in entries:
                if entry.sheet is None:
                    continue
                self.by_key.setdefault(key, []).append(entry)
                self.folded.setdefault(_folded_name(entry.pib_raw), key)
                if when.day == day.day:
                    self.of_day.setdefault(key, []).append(entry)

    def resolve(self, key, pib):
        """Ключ людини в ТАБЕЛІ: точний чи з тими самими літерами після fold
        (і/и, ї/й, апостроф) - чи None."""
        if key in self.by_key:
            return key
        return self.folded.get(_folded_name(pib))

    def files_of(self, unit):
        return sorted({entry.file_name for entries in self.by_key.values() for entry in entries
                       if file_subdivision(entry.file_name) == unit})

    def is_filled(self, files):
        """Чи є за цей день хоч одне значення у файлах files (порожньо - у
        будь-якому файлі)."""
        return any(not files or entry.file_name in files for entries in self.of_day.values() for entry in entries)

    def value(self, key, files):
        """(значення, файл) за цей день: спершу з файлів files, інакше з
        будь-якого."""
        entries = self.of_day.get(key, [])
        preferred = [entry for entry in entries if entry.file_name in files] or entries
        if not preferred:
            return "", ""
        return _value_text(preferred[0].value), preferred[0].file_name

    def rank(self, key):
        return next((str(entry.zvannya) for entry in self.by_key.get(key, ()) if entry.zvannya), "")


def _known_rank(key, tabel_key, roster_by_key, tabel):
    """Звання людини, якщо у відомості його немає: з ОБЛІК, інакше з БЧС."""
    person = roster_by_key.get(key)
    if person is not None and person.rank:
        return str(person.rank)
    return tabel.rank(tabel_key)


def _check_schedule(check, schedule, tabel, files, roster_by_key, ignore):
    """Розбіжності однієї відомості за check.day ([ScheduleRow]); люди, яких
    немає ні в ОБЛІК, ні в БЧС, і нечитані клітинки - у check."""
    unit, number = schedule.unit or _UNKNOWN_UNIT, check.day.day
    rows, seen = [], set()

    def add(kind, pib, rank, **values):
        rows.append(ScheduleRow(unit=unit, file=schedule.file_name, kind=kind, rank=rank,
                                pib=" ".join(str(pib).split()), source=schedule.method, **values))

    for key, person in schedule.people.items():
        pib = person["pib"]
        tabel_key = tabel.resolve(key, pib)
        seen.add(tabel_key)
        if is_ignored(pib, {check.day}, ignore):
            continue
        mark = schedule.marks.get((key, number), "")
        expected = expected_value(mark)
        value, bchs_file = tabel.value(tabel_key, files)
        rank = person.get("rank") or _known_rank(key, tabel_key, roster_by_key, tabel)
        if (key, number) in schedule.unreadable:
            check.manual.append({"unit": unit, "file": schedule.file_name,
                                 "text": f"{pib} - позначку за {check.day:%d.%m.%Y} на скані не прочитано "
                                         f"(у БЧС {value or 'порожньо'})"})
        elif tabel_key is None and key not in roster_by_key:
            if expected:
                check.outsiders.append({"unit": unit, "file": schedule.file_name, "pib": pib, "mark": mark})
        elif tabel_key is None:
            if expected:
                add(MISSING_IN_BCHS, pib, rank, mark=mark)
        elif (value != expected) if expected else (value in (ROP_VALUE, VOP_VALUE)):
            add(MISMATCH, pib, rank, mark=mark, value=value, bchs_file=bchs_file)

    # ТАБЕЛЬ -> відомість: люди файлу БЧС підрозділу з 70/170, яких у
    # відомості немає. Лише коли файл БЧС підрозділу знайдено - інакше це
    # були б люди всіх підрозділів.
    for key in sorted(tabel.of_day):
        value, bchs_file = tabel.value(key, files)
        if key in seen or bchs_file not in files or value not in (ROP_VALUE, VOP_VALUE):
            continue
        pib = tabel.of_day[key][0].pib_raw
        if not is_ignored(pib, {check.day}, ignore):
            add(MISSING_IN_SCHEDULE, pib, _known_rank(key, key, roster_by_key, tabel), value=value, bchs_file=bchs_file)
    return rows


def _why_not_checked(schedule, tabel, files, day):
    """Чому відомість не звірено за day ("" - можна звіряти)."""
    if not schedule.is_read:
        return schedule.reason or "не прочитано"
    other_month = _other_month(schedule, day)
    if other_month:
        return f"це відомість за {other_month}, а звіряється {day:%d.%m.%Y}"
    if not tabel.is_filled(files):
        where = f"файлу БЧС {', '.join(files)}" if files else "файлів БЧС"
        return f"у ТАБЕЛІ {where} за {day:%d.%m.%Y} порожньо"
    return ""


def _not_filled(schedule, rows, day):
    """Чому відомість не звірено, хоч її й прочитано: за day у ній немає
    жодної позначки, а в БЧС люди на РОП/ВОП є. Одна причина замість
    розбіжності в кожного з них. "" - день заповнено або на РОП/ВОП нікого."""
    days = {number for _key, number in [*schedule.marks, *schedule.unreadable]}
    if not rows or day.day in days:
        return ""
    last_day = f" (останній заповнений день - {max(days)})" if days else ""
    return (f"у відомості немає жодної позначки за {day:%d.%m.%Y}{last_day}, а в БЧС на РОП/ВОП - "
            f"{people_count(len(rows))}")


def check_unit_schedules(day, schedule_unit_root, information_unit_dir, roster, cache_dir=None, snapshot=None,
                         progress=None, ignore=()):
    """Звіряє відомості підрозділів за day з ТАБЕЛЬ файлів БЧС - лише цей день.
    roster - люди ОБЛІК (unit_documents.roster_people). snapshot - уже
    прочитані файли БЧС (read_information_unit_snapshot), щоб не читати вдруге;
    None - прочитати з information_unit_dir. progress(прочитано, усього,
    скільки ще секунд чи None) - для utils/progress_line.ProgressLine. ignore -
    кого не звіряти (constants.UNIT_SCHEDULES_IGNORE_LIST: (ПІБ, початок,
    кінець)). Повертає UnitScheduleCheck."""
    check = UnitScheduleCheck(day)
    folder = date_folder(schedule_unit_root, day)
    paths = schedule_files(folder)
    if not paths:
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
    for path in read_with_progress(paths, progress):
        unit = file_subdivision(os.path.basename(path))
        own = [person for person in bchs_people if unit and person.unit == unit]
        people = merge_people(own, roster, bchs_people)
        check.schedules.append(read_unit_schedule(path, people, cache_dir=cache_dir, units_by_key=units_by_key))

    tabel = _Tabel(snapshot, day)
    for schedule in check.schedules:
        unit = schedule.unit or _UNKNOWN_UNIT
        for text in schedule.manual_rows:
            check.manual.append({"unit": unit, "file": schedule.file_name, "text": text})
        files = tabel.files_of(schedule.unit) if schedule.unit else []
        rows = []
        reason = _why_not_checked(schedule, tabel, files, day)
        if not reason:
            rows = _check_schedule(check, schedule, tabel, files, roster_by_key, ignore)
            reason = _not_filled(schedule, rows, day)
        if reason:
            check.unread.append({"unit": unit, "file": schedule.file_name, "reason": reason})
        else:
            check.rows.extend(rows)
        check.summary.append(_summary_row(schedule, files, day, None if reason else len(rows)))
    return check


def _summary_row(schedule, files, day, mismatched):
    """Рядок таблиці "Файли відомостей" (_SUMMARY_COLUMNS без №); mismatched
    None - відомість не звірено."""
    unit = schedule.unit or _UNKNOWN_UNIT
    if schedule.unit and schedule.unit_source and schedule.unit_source != UNIT_FROM_FILE_NAME:
        unit = f"{schedule.unit} ({schedule.unit_source})"
    marked = sum(1 for (_key, number), mark in schedule.marks.items() if number == day.day and expected_value(mark))
    return [unit, schedule.file_name, ", ".join(files) or "файлу БЧС підрозділу немає - з усіх файлів",
            _UNKNOWN if mismatched is None else marked, _UNKNOWN if mismatched is None else mismatched,
            METHOD_LABELS.get(schedule.method, "не прочитано")]


# ---------------------------------------------------------------- пояснення


def describe(item):
    """У чому розбіжність - одним реченням для аркуша й повідомлення
    командирам, напр. "«воп» у відомості, а в БЧС 100 замість 170"."""
    if item.kind == MISSING_IN_BCHS:
        return f"немає в жодному файлі БЧС (ТАБЕЛЬ), а у відомості «{item.mark}»"
    expected = expected_value(item.mark)
    if expected is not None:
        return f"«{item.mark}» у відомості, а в БЧС {item.value or 'порожньо'} замість {expected}"
    in_bchs = f"{item.value} ({'РОП' if item.value == ROP_VALUE else 'ВОП'})"
    if item.kind == MISSING_IN_SCHEDULE:
        return f"немає у відомості підрозділу, а в БЧС {in_bchs}"
    return f"у БЧС {in_bchs}, а у відомості {f'«{item.mark}»' if item.mark else 'порожньо'}"


# ---------------------------------------------------------------- аркуш
#
# Як "Рапорти підрозділів" (content/unit_report_checker.py): угорі - підсумок
# і що робити, далі - людина рядком (що у відомості й що в БЧС поруч), під
# ними - які відомості надійшли і чого не вдалося перевірити.

_UNKNOWN = "—"
_EMPTY, _ABSENT = "порожньо", "немає"
_ROP_VOP_RULE = "роп = 70; воп, тмп, тот = 170"
_MISMATCH_HEADERS = ["№", "Підрозділ", "Звання", "ПІБ", "У чому розбіжність", "У відомості", "У БЧС", "Файл відомості"]
_TEXT_COL, _MARK_COL, _VALUE_COL, _FILE_COL = 4, 5, 6, 7
_WIDTHS = [5, 14, 16, None, 48, 16, 16, 36]
_PIB_COL = 4
# Таблиці під розбіжностями - в об'єднаних клітинках тих самих колонок:
# (заголовок, скільки колонок займає).
_SUMMARY_COLUMNS = [("№", 1), ("Підрозділ", 1), ("Файл відомості", 2), ("ТАБЕЛЬ з файлу БЧС", 1),
                    ("На РОП/ВОП за цю дату", 1), ("Розбіжностей", 1), ("Як прочитано", 1)]
_OUTSIDER_COLUMNS = [("№", 1), ("Підрозділ", 1), ("ПІБ", 2), ("Файл відомості", 1), ("У відомості", 1)]
_MANUAL_COLUMNS = [("№", 1), ("Підрозділ", 1), ("Файл відомості", 2), ("Що перевірити", 3)]
_UNREAD_COLUMNS = [("№", 1), ("Підрозділ", 1), ("Файл відомості", 2), ("Чому не перевірено", 3)]


def _numbered(rows):
    return [[number, *row] for number, row in enumerate(rows, start=1)]


def _file_text(item):
    """Файл відомості; ТАБЕЛЬ узято з файлу БЧС іншого підрозділу - і він."""
    text = f"{item.file} ({item.source})"
    if item.bchs_file and file_subdivision(item.bchs_file) != item.unit:
        text += f"\nБЧС: {item.bchs_file}"
    return text


def _write_mismatches(ws, row, items):
    rows = []
    for item in items:
        text = describe(item)
        rows.append([item.unit, item.rank, item.pib, text[:1].upper() + text[1:],
                     item.mark or (_ABSENT if item.kind == MISSING_IN_SCHEDULE else _EMPTY),
                     item.value or (_ABSENT if item.kind == MISSING_IN_BCHS else _EMPTY), _file_text(item)])
    end = write_table(ws, row, _MISMATCH_HEADERS, _numbered(rows), centered=(0, _MARK_COL, _VALUE_COL),
                      muted=(_FILE_COL,), bold=(_PIB_COL - 1, _MARK_COL, _VALUE_COL),
                      fill=lambda _i, j, _value: MISMATCH_FILL if j == _TEXT_COL else None)
    for index, item in enumerate(items, start=1):
        for col, value in ((_MARK_COL, item.mark), (_VALUE_COL, item.value)):
            if not value:  # "порожньо" чи "немає" - сірим
                ws.cell(row=row + index, column=col + 1).font = MUTED_FONT
    return end


def _summary_fill(index, value):
    if value == _UNKNOWN or value == "не прочитано":
        return NOT_COMPARED_FILL
    if index == 5:
        return MISMATCH_FILL if value else MATCH_FILL
    return None


def _summary_text(check, show_outsiders):
    """Підсумок одним абзацом: скільки відомостей, людей з розбіжностями,
    людей поза ОБЛІК і БЧС (якщо їх показуємо) і незвірених файлів."""
    people = len({normalize_name(item.pib) for item in check.rows})
    parts = [f"Відомостей отримано: {len(check.summary)}", f"з розбіжностями: {people_count(people)}"]
    if check.outsiders and show_outsiders:
        parts.append(f"немає ні в ОБЛІК, ні в БЧС: {len(check.outsiders)}")
    if check.unread:
        parts.append(f"не вдалося звірити: {len(check.unread)}")
    return "; ".join(parts) + "."


def write_unit_schedules_sheet(check, output_path, show_outsiders=True):
    """Аркуш "Відомості підрозділів" у output_path (mis_match.xlsx), лише
    якщо є розбіжності (прохання користувача 18.12.2026); інакше старий
    аркуш прибирається і повертається None. show_outsiders - чи показувати
    список "Немає ні в ОБЛІК, ні в БЧС" (питання в терміналі, index.py)."""
    owns = owns_title(UNIT_SCHEDULES_SHEET_TITLE)
    if not check.rows:
        return drop_own_sheets(output_path, owns)
    widths = list(_WIDTHS)
    widths[_PIB_COL - 1] = pib_column_width(item.pib for item in check.rows)
    wb = open_report_book(output_path, owns)
    ws = wb.create_sheet(UNIT_SCHEDULES_SHEET_TITLE)
    row = write_heading(ws, f"Відомості РОП-ВОП підрозділів за {check.day:%d.%m.%Y}",
                        f"Звірено з ТАБЕЛЕМ у файлах БЧС · {_ROP_VOP_RULE}")
    row = write_note(ws, row, [
        ("Підсумок.", _summary_text(check, show_outsiders)),
        ("Що тут.", f"Хто за {check.day:%d.%m.%Y} у відомості підрозділу на РОП чи ВОП, має мати в ТАБЕЛІ файлу БЧС "
                    "70 чи 170, і навпаки. Нижче - люди, у яких це не сходиться, обидва документи поруч. Інші дні "
                    "не звіряються."),
        ("Що робити.", "Уточніть у командира, де правильно, і виправте відомість чи файл БЧС; готовий текст для "
                       f"командирів - output/Повідомлення_командирам.txt. {one_day_hint(UNIT_SCHEDULES_SHEET_TITLE)}"),
    ], widths)
    # Люди підрозділу - разом, у порядку відомості.
    items = sorted(check.rows, key=lambda item: item.unit)
    people = len({normalize_name(item.pib) for item in items})
    row = write_section(ws, row, f"Розбіжності ({people_count(people)})")
    row = _write_mismatches(ws, row, items)
    row = write_section(ws, row, "Відомості, що надійшли",
                        "Які відомості програма прочитала, з яким ТАБЕЛЕМ звірила і скільки людей з розбіжностями.",
                        widths)
    row = write_spanned(ws, row, _SUMMARY_COLUMNS, _numbered(check.summary), widths, fill=_summary_fill,
                        centered={0, 4, 5})
    if check.outsiders and show_outsiders:
        row = write_section(ws, row, "Немає ні в ОБЛІК, ні в БЧС",
                            "Ці люди за цю дату на РОП/ВОП у відомості, але програма не знайшла їх ні в ОБЛІК, ні у "
                            "файлах БЧС: можливо, ПІБ написано з помилкою або людину ще не внесено. Перевірте ПІБ.",
                            widths)
        row = write_spanned(ws, row, _OUTSIDER_COLUMNS,
                            _numbered([item["unit"], item["pib"], item["file"], item["mark"]]
                                      for item in check.outsiders), widths, centered={0, 4},
                            fill=lambda index, _value: WARNING_FILL if index == 2 else None)
    if check.manual:
        row = write_section(ws, row, "Перевірте вручну",
                            "Рядки скану з позначками, де програма не впізнала людину, і позначки, яких вона не "
                            "прочитала, - подивіться файл відомості й перевірте самі.", widths)
        row = write_spanned(ws, row, _MANUAL_COLUMNS,
                            _numbered([item["unit"], item["file"], item["text"]] for item in check.manual), widths,
                            centered={0}, fill=lambda index, _value: WARNING_FILL if index == 3 else None)
    if check.unread:
        row = write_section(ws, row, "Не перевірено",
                            "Ці відомості програма не змогла прочитати чи звірити - перевірте їх вручну.", widths)
        write_spanned(ws, row, _UNREAD_COLUMNS,
                      _numbered([item["unit"], item["file"], item["reason"]] for item in check.unread), widths,
                      centered={0}, fill=lambda index, _value: NOT_COMPARED_FILL if index == 3 else None)
    set_widths(ws, widths)
    finish_sheet(ws)
    return save_report_book(wb, output_path)


# ---------------------------------------------------------------- повідомлення командирам

MESSAGE_HEADER = ("Командири підрозділів нижчевказаних перевірте відомості РОП/ВОП за {day:%d.%m.%Y} (звірено з "
                  "ТАБЕЛЕМ файлів БЧС):")
OUTSIDER_ISSUE = "немає ні в ОБЛІК, ні у файлах БЧС - перевірте ПІБ"


def message_entries(check, with_outsiders=False):
    """Записи повідомлення командирам (content/commander_message.py):
    розбіжності відомостей з ТАБЕЛЕМ, відомості, які не вдалося перевірити, і,
    якщо with_outsiders (відповідь у терміналі), люди, яких немає ні в ОБЛІК,
    ні в БЧС (прохання користувача 18.12.2026). Нечитані клітинки скану
    командирам не пишуться."""
    entries = [(item.unit, item.pib, [describe(item)]) for item in check.rows]
    entries += [(item["unit"], f"відомість «{item['file']}»", [f"не перевірено: {item['reason']}"])
                for item in check.unread]
    if with_outsiders:
        entries += [(item["unit"], item["pib"], [OUTSIDER_ISSUE]) for item in check.outsiders]
    return entries
