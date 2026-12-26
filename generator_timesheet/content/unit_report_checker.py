"""Рапорти підрозділів (resources/report_unit/ДД.ММ.РРРР) проти рапорту
батальйону за ту саму дату (resources/report) - в обидва боки (рішення
користувача 15.12.2026).

Звіряються лише зміни за цю дату (_is_of_day, рішення користувача
25.12.2026): зміна з давнішою датою (батальйон записав 16.12 у рапорті за
17.12) не показується, інакше щоразу доводилось вносити людину в
"Ігнорування розбіжностей". Різні дати однієї зміни - розбіжність, якщо хоч
одна з них - дата рапортів.

- підрозділ -> батальйон: кожна зміна з рапорту підрозділу є в рапорті
  батальйону. Та сама людина з тією самою датою в рапорті за день D, D-1 чи
  D-2 - гаразд (підрозділ міг подати зміну раніше); людина є, але з іншою
  датою - "інша дата"; людина лише згадана в тексті рапорту D - гаразд;
  інакше - "немає в рапорті батальйону".
Підрозділ "без рапорту" - кожен з BCHS_EXPECTED_SUBDIVISIONS, чийого
рапорту за дату немає: рапорт подають усі підрозділи (рішення користувача).

- батальйон -> підрозділ: зміни рапорту D (без розділу "Поза межами...":
  ні його подій, ні "Продовжено відрядження ...") людей
  підрозділу U (за ПІДРОЗДІЛ в ОБЛІК) мають бути в рапорті U за D чи D-1.
  Лише для підрозділів, чий рапорт прочитано (UnitReport.is_read): інакше
  невідомо, чи людини там справді немає.

Людина з таблиці "Ігнорування розбіжностей" НАЛАШТУВАННЯ.xlsx (звірка
"Рапорти підрозділів", constants.UNIT_REPORTS_IGNORE_LIST) на аркуші не
показується, якщо в її період входить дата рапортів чи дата зміни в рапорті
підрозділу або батальйону (користувач вписав дату зміни з рапорту
батальйону, 16.12, а рапорти були за 17.12).

Результат - аркуш "Рапорти підрозділів" спільного mis_match.xlsx."""

import os
from dataclasses import dataclass, field
from datetime import timedelta

from docx import Document

from constants import BCHS_EXPECTED_SUBDIVISIONS, FREEFORM_GROUP_KEYWORD
from content.daily_report_reader import (
    _extended_business_trip_date,
    extract_status_events,
    report_date_from_filename,
)
from content.mismatch_workbook import (
    UNIT_REPORTS_SHEET_TITLE,
    drop_own_sheets,
    open_report_book,
    owns_title,
    save_report_book,
)
from content.ocr_engine import fold_word
from content.oblik_timesheet import normalize_name
from content.report_pib_column import pib_column_width
from content.unit_check_sheet import (
    BOLD_FONT,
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
from content.unit_documents import (
    METHOD_LABELS,
    SCAN_METHOD,
    make_person,
    merge_people,
    name_in_words,
    ratio,
    text_words,
    unit_of_file,
)
from content.unit_report_reader import UNIT_FROM_FILE_NAME, read_unit_report, report_files
from utils.progress_line import read_with_progress

MISSING_IN_BATTALION = "немає в рапорті батальйону"
OTHER_DATE = "інша дата"
MISSING_IN_UNIT = "немає в рапорті підрозділу"
_LOOKBACK_DAYS = 2
_UNKNOWN_UNIT = "не визначено"


@dataclass
class UnitReportCheck:
    day: object
    battalion_path: str = None
    reports: list = field(default_factory=list)
    mismatches: list = field(default_factory=list)
    manual: list = field(default_factory=list)
    unread: list = field(default_factory=list)
    missing_units: list = field(default_factory=list)
    error: str = ""
    no_files: bool = False
    report_path: str = None


def date_folder(root, day):
    return os.path.join(root, day.strftime("%d.%m.%Y"))


def battalion_report_path(report_dir, day):
    """Рапорт батальйону за day (дата в назві файлу .docx) чи None."""
    if not os.path.isdir(report_dir):
        return None
    for name in sorted(os.listdir(report_dir)):
        if name.startswith("~$") or not name.lower().endswith(".docx"):
            continue
        if report_date_from_filename(name) == day:
            return os.path.join(report_dir, name)
    return None


def _docx_words(path):
    document = Document(path)
    texts = [paragraph.text for paragraph in document.paragraphs]
    for table in document.tables:
        texts.extend(cell.text for row in table.rows for cell in row.cells)
    return text_words(" ".join(texts))


def _same_person(change, pib_raw):
    if not pib_raw:
        return False
    if change.key and change.key == normalize_name(pib_raw):
        return True
    if not change.from_ocr:
        return name_in_words(change.pib, text_words(pib_raw))
    left = [fold_word(word) for word in change.pib.split()]
    right = [fold_word(word) for word in str(pib_raw).split()]
    if len(left) < 3 or len(right) < 3:
        return False
    return ratio(left[0], right[0]) >= 0.8 and max(ratio(left[1], right[1]), ratio(left[2], right[2])) >= 0.75


def _event_text(event):
    effective = event.get("effective_date")
    when = effective.strftime("%d.%m.%Y") if effective else "без дати"
    heading = " ".join(str(event.get("heading") or "").split()).rstrip(":")
    status = f"({event.get('status') or '?'})"
    return f"{when}: {heading} {status}" if heading else f"{when} {status}"


def _is_of_day(dates, day):
    """Чи звіряти зміну з датами dates у звірці за day: лише коли day серед
    них. Зміна без дати - теж: рапорт за day, а давнішою вона не названа."""
    dates = set(dates) - {None}
    return not dates or day in dates


def _change_dates(change):
    """Дати зміни рапорту підрозділу: дія і решта можливих (UnitChange.extra_dates)."""
    return {change.date, *change.extra_dates}


def _change_text(change):
    parts = [" ".join(change.section.split())[:80]]
    if change.heading:
        parts.append(change.heading)
    parts.append(change.date.strftime("%d.%m.%Y") if change.date else (change.date_text or "без дати"))
    if change.place:
        parts.append(change.place)
    return "; ".join(part for part in parts if part)


def _change_brief(change):
    """Коротко для повідомлення командирам: "прибув 17.12.2026 (звідки)"."""
    when = change.date.strftime("%d.%m.%Y") if change.date else (change.date_text or "без дати")
    text = f"{change.direction} {when}".strip()
    return f"{text} ({' '.join(change.place.split())})" if change.place else text


def ignored_periods(pib, ignore_list):
    """[(початок, кінець)] записів ignore_list (таблиця "Ігнорування
    розбіжностей" НАЛАШТУВАННЯ.xlsx: (ПІБ, початок, кінець)) цієї людини."""
    key = normalize_name(pib)
    return [(start, end) for name, start, end in ignore_list if normalize_name(name) == key]


def is_ignored(pib, days, ignore_list):
    """Людину pib не показувати: хоч одна з дат days - у її періоді
    (ignored_periods)."""
    periods = ignored_periods(pib, ignore_list)
    return any(start <= day <= end for day in days if day for start, end in periods)


def _report_row(report, change, kind, events=()):
    """Рядок розбіжності зміни change рапорту підрозділу; events - події тієї
    самої людини в рапорті батальйону (з іншою датою). "dates" - дати зміни в
    обох рапортах (для таблиці "Ігнорування розбіжностей")."""
    return {
        "unit": report.unit or _UNKNOWN_UNIT, "file": report.file_name, "kind": kind, "rank": change.rank,
        "pib": change.pib, "unit_side": _change_text(change), "unit_brief": _change_brief(change),
        "unit_changes": [_change_brief(change)],
        "battalion_side": "\n".join(_event_text(event) for event in events),
        "source": "скан" if change.from_ocr else "текст",
        "dates": {change.date, *(event.get("effective_date") for event in events)} - {None},
    }


def check_unit_reports(day, report_unit_root, report_dir, roster, extra_people=(), cache_dir=None, progress=None,
                       ignore=()):
    """Звіряє рапорти підрозділів за day з рапортом батальйону. roster -
    люди ОБЛІК (unit_documents.roster_people), extra_people - інші кандидати
    для сканів (люди з БЧС), progress(прочитано, усього, скільки ще секунд
    чи None) - для utils/progress_line.ProgressLine, ignore - кого не
    показувати (constants.UNIT_REPORTS_IGNORE_LIST: (ПІБ, початок, кінець)).
    Повертає UnitReportCheck (без запису файлу - write_unit_reports_sheet)."""
    check = UnitReportCheck(day)
    folder = date_folder(report_unit_root, day)
    files = report_files(folder)
    if not files:
        check.error = f"Немає рапортів підрозділів за {day:%d.%m.%Y} ({folder})."
        check.no_files = True
        return check
    check.battalion_path = battalion_report_path(report_dir, day)
    if check.battalion_path is None:
        check.error = (f"Немає рапорту батальйону за {day:%d.%m.%Y} у {report_dir} - "
                       "рапорти підрозділів не звірено.")
        return check

    battalion = []  # (дата рапорту, події)
    for offset in range(_LOOKBACK_DAYS + 1):
        path = check.battalion_path if offset == 0 else battalion_report_path(report_dir, day - timedelta(days=offset))
        if path:
            events, _unresolved = extract_status_events(path)
            battalion.append((day - timedelta(days=offset), events))
    today_events = battalion[0][1]
    battalion_words = _docx_words(check.battalion_path)

    roster_by_key = {person.key: person for person in roster}
    battalion_people = [person for person in (make_person(event["pib_raw"], source="рапорт батальйону")
                                              for event in today_events) if person]
    people = merge_people(roster, extra_people, battalion_people)

    for path in read_with_progress(files, progress):
        check.reports.append(read_unit_report(path, people, cache_dir=cache_dir))
    for report in check.reports:
        if not report.is_read:
            check.unread.append({"unit": report.unit or _UNKNOWN_UNIT, "file": report.file_name,
                                 "reason": report.reason or "не прочитано"})
        for text in report.manual_rows:
            check.manual.append({"unit": report.unit or _UNKNOWN_UNIT, "file": report.file_name, "text": text})
        for change in report.changes:
            _check_change(check, report, change, battalion, battalion_words)

    todays = [event for event in today_events if _is_of_day({event.get("effective_date")}, day)]
    _check_battalion_side(check, todays, roster_by_key, report_unit_root, people, cache_dir)
    check.mismatches = [row for row in check.mismatches if not is_ignored(row["pib"], {day, *row["dates"]}, ignore)]
    reported_units = {report.unit for report in check.reports if report.unit}
    check.missing_units = [unit for unit in BCHS_EXPECTED_SUBDIVISIONS if unit not in reported_units]
    return check


def _add_mismatch(check, row):
    """Рядок розбіжності. Та сама людина того самого файлу з тією самою
    розбіжністю (у рапорті підрозділу - і в ПРИБУЛИ, і у ВИБУЛИ) - один рядок
    з обома змінами."""
    same = ("file", "kind", "pib", "battalion_side")
    for existing in check.mismatches:
        if all(existing[key] == row[key] for key in same):
            if row["unit_side"] not in existing["unit_side"].split("\n"):
                existing["unit_side"] = "\n".join(part for part in (existing["unit_side"], row["unit_side"]) if part)
                existing["unit_brief"] = "; ".join(part for part in (existing["unit_brief"], row["unit_brief"]) if part)
                existing["unit_changes"] = existing.get("unit_changes", []) + row.get("unit_changes", [])
            existing["dates"] |= row["dates"]
            return
    check.mismatches.append(row)


def _check_change(check, report, change, battalion, battalion_words):
    dates = _change_dates(change)
    matches = [event for _day, events in battalion for event in events if _same_person(change, event.get("pib_raw"))]
    if not _is_of_day(dates | {event.get("effective_date") for event in matches}, check.day):
        return
    if matches:
        if change.date is None or any(event.get("effective_date") in dates for event in matches):
            return
        _add_mismatch(check, _report_row(report, change, OTHER_DATE, matches))
        return
    if name_in_words(change.pib, battalion_words):
        return
    _add_mismatch(check, _report_row(report, change, MISSING_IN_BATTALION))


def _is_freeform_event(event):
    """Подія розділу "Поза межами..." рапорту батальйону: її в рапорті
    підрозділу може й не бути (лікування, продовжене відрядження)."""
    heading = str(event.get("heading") or "")
    return heading == FREEFORM_GROUP_KEYWORD or _extended_business_trip_date(heading) is not None


def _check_battalion_side(check, events, roster_by_key, report_unit_root, people, cache_dir):
    """Батальйон -> підрозділ: events - зміни рапорту батальйону за check.day."""
    read_by_unit = {}
    for report in check.reports:
        if report.unit and report.is_read:
            read_by_unit.setdefault(report.unit, []).append(report)
    previous = {}

    def previous_reports(unit):
        if unit not in previous:
            folder = date_folder(report_unit_root, check.day - timedelta(days=1))
            previous[unit] = [read_unit_report(path, people, cache_dir=cache_dir) for path in report_files(folder)
                              if unit_of_file(path) == unit]
        return previous[unit]

    for event in events:
        if _is_freeform_event(event):
            continue
        person = roster_by_key.get(normalize_name(event.get("pib_raw")))
        unit = person.unit if person else None
        if unit not in read_by_unit:
            continue
        pib = event.get("pib_raw")
        if any(report.mentions(pib) for report in read_by_unit[unit]):
            continue
        if any(report.mentions(pib) for report in previous_reports(unit)):
            continue
        report = read_by_unit[unit][0]
        check.mismatches.append({
            "unit": unit, "file": report.file_name, "kind": MISSING_IN_UNIT, "rank": person.rank or "",
            "pib": pib, "unit_side": "", "unit_brief": "", "unit_changes": [], "battalion_side": _event_text(event),
            "source": "скан" if report.method == SCAN_METHOD else "текст",
            "dates": {event.get("effective_date")} - {None},
        })


# ---------------------------------------------------------------- аркуш
#
# Для звичайного користувача (прохання 22.12.2026): угорі - підсумок і що
# робити, далі розбіжності (рапорти поруч - що в підрозділу, що в батальйону),
# і лише під ними - які рапорти надійшли і що не вдалося прочитати.

_KIND_LABELS = {
    OTHER_DATE: "Різні дати",
    MISSING_IN_BATTALION: "Немає в рапорті батальйону",
    MISSING_IN_UNIT: "Немає в рапорті підрозділу",
}
_KIND_FILLS = {OTHER_DATE: WARNING_FILL, MISSING_IN_BATTALION: MISMATCH_FILL, MISSING_IN_UNIT: MISMATCH_FILL}
_ABSENT = "немає"
_NOT_READ = "не прочитано"
_UNKNOWN = "—"
_MISMATCH_HEADERS = ["№", "Підрозділ", "Звання", "ПІБ", "Що не так", "У рапорті підрозділу", "У рапорті батальйону",
                     "Файл підрозділу"]
_KIND_COL, _UNIT_SIDE_COL, _BATTALION_SIDE_COL, _FILE_COL = 4, 5, 6, 7
_WIDTHS = [5, 14, 16, None, 22, 40, 40, 34]
_PIB_COL = 4
# Таблиці під розбіжностями - в об'єднаних клітинках тих самих колонок.
_FILES_COLUMNS = [("№", 1), ("Підрозділ", 1), ("Файл рапорту", 2), ("Як прочитано", 1), ("Змін за цю дату", 1),
                  ("Розбіжностей", 1)]
_MANUAL_COLUMNS = [("№", 1), ("Підрозділ", 1), ("Файл рапорту", 2), ("Розпізнаний текст рядка", 3)]
_UNREAD_COLUMNS = [("№", 1), ("Підрозділ", 1), ("Файл рапорту", 2), ("Чому не перевірено", 3)]


def _files_rows(check):
    per_file = {}
    for row in check.mismatches:
        per_file[row["file"]] = per_file.get(row["file"], 0) + 1
    rows = []
    for number, report in enumerate(check.reports, start=1):
        if not report.is_read:
            # Не прочитано - не "0 змін, 0 розбіжностей" (зелене), а невідомо.
            changes = mismatches = _UNKNOWN
        elif report.no_changes and not report.changes:
            changes, mismatches = "змін не відбулося", per_file.get(report.file_name, 0)
        else:
            changes = sum(1 for change in report.changes if _is_of_day(_change_dates(change), check.day))
            mismatches = per_file.get(report.file_name, 0)
        unit = report.unit or _UNKNOWN_UNIT
        if report.unit and report.unit_source and report.unit_source != UNIT_FROM_FILE_NAME:
            unit = f"{report.unit} ({report.unit_source})"
        method = METHOD_LABELS.get(report.method, report.method) if report.method else _NOT_READ
        rows.append([number, unit, report.file_name, method, changes, mismatches])
    return rows


def _files_fill(index, value):
    if value == _UNKNOWN or (index == 3 and value == _NOT_READ):
        return NOT_COMPARED_FILL
    if index == 5:
        return MISMATCH_FILL if value else MATCH_FILL
    return None


def _subtitle(check):
    battalion = os.path.basename(check.battalion_path) if check.battalion_path else "немає"
    return f"Звірено з рапортом батальйону: {battalion}"


def _summary(check):
    """Підсумок одним абзацом: скільки рапортів, хто без рапорту, скільки
    людей з розбіжностями і нечитаних файлів."""
    people = len({normalize_name(row["pib"]) for row in check.mismatches})
    parts = [f"Рапортів отримано: {len(check.reports)}", f"з розбіжностями: {people_count(people)}"]
    if check.unread:
        parts.append(f"не вдалося прочитати: {len(check.unread)}")
    text = "; ".join(parts) + "."
    if check.missing_units:
        text += f" Без рапорту за {check.day:%d.%m.%Y}: " + ", ".join(check.missing_units) + "."
    return text


def _mismatch_rows(check):
    rows = []
    for number, item in enumerate(check.mismatches, start=1):
        unit_side = "\n".join(item.get("unit_changes") or []) or _ABSENT
        file_text = f"{item['file']} ({item['source']})"
        rows.append([number, item["unit"], item["rank"], item["pib"], _KIND_LABELS.get(item["kind"], item["kind"]),
                     unit_side, item["battalion_side"] or _ABSENT, file_text])
    return rows


def write_unit_reports_sheet(check, output_path):
    """Аркуш "Рапорти підрозділів" у output_path (mis_match.xlsx). Пишеться,
    лише якщо є розбіжності (прохання користувача 18.12.2026); тоді під ними
    - і рапорти, що надійшли, рядки для ручної перевірки й непрочитані файли,
    а вгорі - підсумок з підрозділами без рапорту. Розбіжностей немає -
    старий аркуш прибирається і повертається None."""
    owns = owns_title(UNIT_REPORTS_SHEET_TITLE)
    if not check.mismatches:
        return drop_own_sheets(output_path, owns)
    widths = list(_WIDTHS)
    widths[_PIB_COL - 1] = pib_column_width(item["pib"] for item in check.mismatches)
    wb = open_report_book(output_path, owns)
    ws = wb.create_sheet(UNIT_REPORTS_SHEET_TITLE)
    row = write_heading(ws, f"Рапорти підрозділів за {check.day:%d.%m.%Y}", _subtitle(check))
    row = write_note(ws, row, [
        ("Підсумок.", _summary(check)),
        ("Що тут.", f"Кожна зміна (прибув / вибув) за {check.day:%d.%m.%Y} з рапорту підрозділу має бути в рапорті "
                    "батальйону, а зміна з рапорту батальйону - у рапорті підрозділу людини. Нижче - люди, у яких "
                    "рапорти не сходяться, обидва рапорти поруч. Зміни за інші дати не звіряються."),
        ("Що робити.", "Уточніть у командира підрозділу й виправте рапорт, де помилка; готовий текст для "
                       "командирів - output/Повідомлення_командирам.txt. " + one_day_hint(UNIT_REPORTS_SHEET_TITLE)),
    ], widths)

    people = len({normalize_name(item["pib"]) for item in check.mismatches})
    row = write_section(ws, row, f"Розбіжності ({people_count(people)})")
    kinds = [item["kind"] for item in check.mismatches]
    end = write_table(ws, row, _MISMATCH_HEADERS, _mismatch_rows(check), centered=(0,), muted=(_FILE_COL,),
                      bold=(3,), fill=lambda i, j, _value: _KIND_FILLS.get(kinds[i]) if j == _KIND_COL else None)
    for index, item in enumerate(check.mismatches):
        # "немає" - сірим: тут нема з чим порівнювати.
        for col, side in ((_UNIT_SIDE_COL, item.get("unit_changes")), (_BATTALION_SIDE_COL, item["battalion_side"])):
            if not side:
                ws.cell(row=row + 1 + index, column=col + 1).font = MUTED_FONT
        ws.cell(row=row + 1 + index, column=_KIND_COL + 1).font = BOLD_FONT
    row = end

    row = write_section(ws, row, "Рапорти, що надійшли",
                        "Які файли програма прочитала і скільки в кожному змін за цю дату.", widths)
    row = write_spanned(ws, row, _FILES_COLUMNS, _files_rows(check), widths, fill=_files_fill,
                        centered={0, 4, 5})
    if check.manual:
        row = write_section(ws, row, "Перевірте вручну",
                            "Рядки скану з датою, де програма не впізнала людину, - подивіться файл і перевірте "
                            "самі.", widths)
        row = write_spanned(ws, row, _MANUAL_COLUMNS,
                            [[number, item["unit"], item["file"], item["text"]]
                             for number, item in enumerate(check.manual, start=1)], widths,
                            fill=lambda index, _value: WARNING_FILL if index == 3 else None, centered={0})
    if check.unread:
        row = write_section(ws, row, "Не перевірено",
                            "Ці рапорти програма не змогла прочитати - перевірте їх вручну.", widths)
        write_spanned(ws, row, _UNREAD_COLUMNS,
                      [[number, item["unit"], item["file"], item["reason"]]
                       for number, item in enumerate(check.unread, start=1)], widths,
                      fill=lambda index, _value: NOT_COMPARED_FILL if index == 3 else None, centered={0})
    set_widths(ws, widths)
    finish_sheet(ws)
    return save_report_book(wb, output_path)


# ---------------------------------------------------------------- повідомлення командирам

MESSAGE_HEADER = ("Командири підрозділів нижчевказаних перевірте щоденні рапорти за {day:%d.%m.%Y} "
                  "(звірено з рапортом батальйону):")


def _message_issue(row):
    battalion = row["battalion_side"].replace("\n", "; ")
    if row["kind"] == OTHER_DATE:
        return f"інша дата: у рапорті підрозділу {row['unit_brief']}, у рапорті батальйону {battalion}"
    if row["kind"] == MISSING_IN_UNIT:
        return f"немає в рапорті підрозділу, а в рапорті батальйону {battalion}"
    return f"у рапорті підрозділу {row['unit_brief']}, а в рапорті батальйону цієї зміни немає"


def message_entries(check):
    """Записи повідомлення командирам (content/commander_message.py):
    розбіжності, рапорти, які не вдалося перевірити, і підрозділи без
    рапорту (прохання користувача 18.12.2026)."""
    entries = [(row["unit"], row["pib"], [_message_issue(row)]) for row in check.mismatches]
    entries += [(item["unit"], f"рапорт «{item['file']}»", [f"не перевірено: {item['reason']}"])
                for item in check.unread]
    entries += [(unit, f"рапорт за {check.day:%d.%m.%Y}", ["не надійшов"]) for unit in check.missing_units]
    return entries
