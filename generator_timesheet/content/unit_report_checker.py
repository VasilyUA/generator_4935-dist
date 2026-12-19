"""Рапорти підрозділів (resources/report_unit/ДД.ММ.РРРР) проти рапорту
батальйону за ту саму дату (resources/report) - в обидва боки (рішення
користувача 15.12.2026):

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
from content.unit_check_sheet import MISMATCH_FILL, WARNING_FILL, set_widths, write_table, write_title
from content.unit_documents import (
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
    section = change.section.lower()
    verb = "прибув" if "прибул" in section else "вибув" if "вибул" in section else ""
    when = change.date.strftime("%d.%m.%Y") if change.date else (change.date_text or "без дати")
    text = f"{verb} {when}".strip()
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

    _check_battalion_side(check, today_events, roster_by_key, report_unit_root, people, cache_dir)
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
            existing["dates"] |= row["dates"]
            return
    check.mismatches.append(row)


def _check_change(check, report, change, battalion, battalion_words):
    matches = [event for _day, events in battalion for event in events if _same_person(change, event.get("pib_raw"))]
    if matches:
        dates = {change.date, *change.extra_dates}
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


def _check_battalion_side(check, today_events, roster_by_key, report_unit_root, people, cache_dir):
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

    for event in today_events:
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
            "pib": pib, "unit_side": "", "unit_brief": "", "battalion_side": _event_text(event),
            "source": "скан" if report.method == SCAN_METHOD else "текст",
            "dates": {event.get("effective_date")} - {None},
        })


# ---------------------------------------------------------------- аркуш

_MISMATCH_HEADERS = ["Підрозділ", "Файл", "Розбіжність", "Звання", "ПІБ", "Рапорт підрозділу (розділ; дата; куди/звідки)",
                     "Рапорт батальйону", "Прочитано"]


def _summary_rows(check):
    per_file = {}
    for row in check.mismatches:
        per_file[row["file"]] = per_file.get(row["file"], 0) + 1
    rows = []
    for report in check.reports:
        if report.no_changes and not report.changes:
            changes = "змін не відбулося"
        else:
            changes = len(report.changes)
        unit = report.unit or _UNKNOWN_UNIT
        if report.unit and report.unit_source and report.unit_source != UNIT_FROM_FILE_NAME:
            unit = f"{report.unit} ({report.unit_source})"
        rows.append([unit, report.file_name, report.method or "не прочитано", changes,
                     per_file.get(report.file_name, 0)])
    return rows


def write_unit_reports_sheet(check, output_path):
    """Аркуш "Рапорти підрозділів" у output_path (mis_match.xlsx). Пишеться,
    лише якщо є розбіжності (прохання користувача 18.12.2026); тоді під ними
    - і рядки для ручної перевірки, непрочитані файли й підрозділи без
    рапорту. Розбіжностей немає - старий аркуш прибирається і повертається
    None."""
    owns = owns_title(UNIT_REPORTS_SHEET_TITLE)
    if not check.mismatches:
        return drop_own_sheets(output_path, owns)
    wb = open_report_book(output_path, owns)
    ws = wb.create_sheet(UNIT_REPORTS_SHEET_TITLE)
    battalion = os.path.basename(check.battalion_path) if check.battalion_path else "немає"
    row = write_title(ws, 1, f"Рапорти підрозділів за {check.day:%d.%m.%Y} проти рапорту батальйону ({battalion})")
    row += 1
    row = write_table(ws, row, ["Підрозділ", "Файл", "Прочитано", "Змін у рапорті", "Розбіжностей"],
                      _summary_rows(check), centered=(2, 3, 4),
                      fill=lambda _i, j, value: MISMATCH_FILL if j == 4 and value else None)
    if check.mismatches:
        row = write_title(ws, row, "Розбіжності")
        rows = [[item["unit"], item["file"], item["kind"], item["rank"], item["pib"], item["unit_side"],
                 item["battalion_side"], item["source"]] for item in check.mismatches]
        row = write_table(ws, row, _MISMATCH_HEADERS, rows, centered=(7,),
                          fill=lambda _i, j, _value: MISMATCH_FILL if j == 2 else None)
    if check.manual:
        row = write_title(ws, row, "Перевірте вручну: рядки скану з датою, де людину не впізнано")
        row = write_table(ws, row, ["Підрозділ", "Файл", "Розпізнаний текст рядка"],
                          [[item["unit"], item["file"], item["text"]] for item in check.manual],
                          fill=lambda _i, j, _value: WARNING_FILL if j == 2 else None)
    if check.unread:
        row = write_title(ws, row, "Не перевірено")
        row = write_table(ws, row, ["Підрозділ", "Файл", "Причина"],
                          [[item["unit"], item["file"], item["reason"]] for item in check.unread])
    if check.missing_units:
        write_title(ws, row, f"Без рапорту за {check.day:%d.%m.%Y}: " + ", ".join(check.missing_units))
    set_widths(ws, [22, 40, 26, 18, 38, 60, 60, 12])
    ws.freeze_panes = "A2"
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
