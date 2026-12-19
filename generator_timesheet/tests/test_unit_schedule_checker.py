"""Відомості РОП-ВОП підрозділів проти ТАБЕЛЬ файлів БЧС (вигадані ПІБ і
підрозділи)."""

import io
import os
from datetime import date, datetime

import openpyxl
import pytest
from openpyxl import Workbook

import content.bchs_subdivisions as bchs_subdivisions
import content.unit_documents as unit_documents
import content.unit_schedule_checker as checker
from content.mismatch_workbook import UNIT_SCHEDULES_SHEET_TITLE
from content.unit_documents import make_person
from content.unit_schedule_reader import month_of_text
from tests.pdf_fixtures import make_pdf, table, text

UNITS = ("Альфа", "Браво")
DAY = datetime(2026, 12, 5).date()
P = {number: f"{word.upper()} {word} {word}" for number, word in enumerate(
    ("Перший", "Другий", "Третій", "Четвертий", "П'ятий", "Шостий", "Сьомий", "Восьмий"), start=1)}
STRANGER = "НЕВІДОМИЙ Невідомий Невідомий"


@pytest.fixture(autouse=True)
def fake_units(monkeypatch):
    fake = lambda name, subdivisions=UNITS: bchs_subdivisions.file_subdivision(name, UNITS)  # noqa: E731
    monkeypatch.setattr(unit_documents, "file_subdivision", fake)
    monkeypatch.setattr(checker, "file_subdivision", fake)


def _roster():
    units = {8: "Браво"}
    return [make_person(pib, units.get(number, "Альфа"), "солдат", "ОБЛІК") for number, pib in P.items()]


def _tabel(path, people, year=2026, month=12, days=10):
    """Файл БЧС з аркушем ТАБЕЛЬ: people - {ПІБ: {день: значення}}."""
    wb = Workbook()
    ws = wb.active
    ws.title = "ТАБЕЛЬ"
    for col, value in enumerate(["Посада", "Звання", "ПІБ", "ДАТА"], start=1):
        ws.cell(row=1, column=col, value=value)
    for day in range(1, days + 1):
        ws.cell(row=2, column=3 + day, value=datetime(year, month, day))
    for row, (pib, values) in enumerate(people.items(), start=3):
        ws.cell(row=row, column=1, value="стрілець")
        ws.cell(row=row, column=2, value="солдат")
        ws.cell(row=row, column=3, value=pib)
        for day, value in values.items():
            ws.cell(row=row, column=3 + day, value=value)
    wb.save(path)


def _statement(path, people, title="ВІДОМІСТЬ РОП-ВОП за грудень 2026 року", days=10):
    """Відомість у Excel, як у підрозділів: people - {ПІБ: {день: позначка}}."""
    wb = Workbook()
    ws = wb.active
    ws.cell(row=1, column=3, value=title)
    ws.cell(row=6, column=2, value="Прізвище,\nвласне ім'я")
    for day in range(1, days + 1):
        ws.cell(row=6, column=2 + day, value=f"{day:02d}")
    for row, (pib, marks) in enumerate(people.items(), start=7):
        ws.cell(row=row, column=2, value=pib)
        for day, mark in marks.items():
            ws.cell(row=row, column=2 + day, value=mark)
    wb.save(path)


@pytest.fixture
def folders(tmp_path):
    root, bchs = tmp_path / "schedule_unit", tmp_path / "information_unit"
    (root / "05.12.2026").mkdir(parents=True)
    bchs.mkdir()
    return str(root), str(bchs)


def test_excel_statement_checked_both_ways(folders):
    root, bchs = folders
    _tabel(os.path.join(bchs, "Альфа БЧС.xlsx"), {
        P[1]: {1: 70, 2: 70, 3: 70, 4: 30, 5: 30, 8: 30},
        P[2]: {day: 170 for day in range(1, 6)},
        P[3]: {day: 100 for day in range(1, 6)},
        P[4]: {1: 30, 4: 170},
        P[7]: {1: 70},
    })
    _statement(os.path.join(root, "05.12.2026", "Альфа РОП-ВОП.xlsx"), {
        P[1]: {1: "роп", 2: "роп", 3: "роп", 8: "роп"},  # 8-ме - після обраної дати
        P[2]: {day: "тмп" for day in range(1, 6)},
        P[3]: {2: "воп"},
        P[4]: {4: "х"},
        P[5]: {1: "воп"},
        STRANGER: {1: "роп", 2: "роп"},
    })
    check = checker.check_unit_schedules(DAY, root, bchs, _roster())

    assert check.error == "" and check.unread == []
    found = {(row.kind, row.pib): row.bad_days for row in check.rows}
    assert found == {
        (checker.MISMATCH, P[3]): {2},
        (checker.MISMATCH, P[4]): {4},
        (checker.MISSING_IN_BCHS, P[5]): {1},
        (checker.MISSING_IN_SCHEDULE, P[7]): {1},
    }
    third = next(row for row in check.rows if row.pib == P[3])
    assert third.schedule_values == {2: "воп"} and third.bchs_values[2] == "100"
    assert third.bchs_file == "Альфа БЧС.xlsx" and third.source == "текст"
    assert [item["pib"] for item in check.outsiders] == [STRANGER]
    assert check.max_day == 5
    unit, file_name, method, month, days = check.summary[0][:5]
    assert (unit, file_name, method, month, days) == ("Альфа", "Альфа РОП-ВОП.xlsx", "текст", "грудень 2026", "1-5")

    # Повідомлення командирам (прохання користувача 18.12.2026); людей, яких
    # немає ні в ОБЛІК, ні в БЧС, - лише якщо так відповіли в терміналі.
    entries = checker.message_entries(check)
    assert ("Альфа", P[3], ["2 грудня: «воп» у відомості, а в БЧС 100 замість 170"]) in entries
    assert ("Альфа", P[5], ["немає в жодному файлі БЧС (ТАБЕЛЬ), а у відомості РОП/ВОП:",
                            "1 грудня: «воп» у відомості"]) in entries
    assert len(entries) == 4 and all(pib != STRANGER for _unit, pib, _issues in entries)
    assert checker.message_entries(check, with_outsiders=True)[4:] == [("Альфа", STRANGER, [checker.OUTSIDER_ISSUE])]


def test_days_of_the_settings_ignore_list_are_not_checked(folders):
    """Таблиця "Ігнорування розбіжностей" НАЛАШТУВАННЯ.xlsx, звірка
    "Відомості підрозділів": дні людини з періоду не звіряються (сірі); не
    лишилось розбіжностей - людини на аркуші немає."""
    root, bchs = folders
    _tabel(os.path.join(bchs, "Альфа БЧС.xlsx"), {
        P[3]: {day: 100 for day in range(1, 6)},
        P[4]: {1: 30, 4: 170},
        P[7]: {1: 70},
    })
    _statement(os.path.join(root, "05.12.2026", "Альфа РОП-ВОП.xlsx"), {
        P[3]: {2: "воп"},
        P[4]: {4: "х"},
        P[5]: {1: "воп"},
        STRANGER: {1: "роп"},
    })
    december = date(2026, 12, 1)
    ignore = [(P[3], december.replace(day=2), december.replace(day=2)),
              (P[4], december, december.replace(day=3)),  # розбіжність 4-го лишається
              (P[5], december, december),
              (P[7], december, december),
              (STRANGER, december.replace(day=3), december.replace(day=9))]

    check = checker.check_unit_schedules(DAY, root, bchs, _roster(), ignore=ignore)

    [row] = check.rows
    assert (row.pib, row.bad_days, row.ignored_days) == (P[4], {4}, {1})
    assert checker.describe(row)[-1] == "1 грудня: не звірено - так у НАЛАШТУВАННЯ.xlsx («Ігнорування розбіжностей»)"
    assert check.outsiders == []
    assert check.summary[0][7] == 1  # людей з розбіжностями


def test_pdf_statement_and_statement_of_another_month(folders):
    root, bchs = folders
    _tabel(os.path.join(bchs, "Браво БЧС.xlsx"), {P[8]: {1: 70, 2: 170, 3: 170}})
    header = ["№", "Прізвище, ім'я, по батькові"] + [f"{day:02d}" for day in range(1, 6)]
    make_pdf(os.path.join(root, "05.12.2026", "Браво відомість.pdf"), [[
        text(60, 40, "ВІДОМІСТЬ особового складу на РОП-ВОП за грудень 2026 року"),
        table(40, 80, [25, 200] + [40] * 5, [header, ["1", P[8], "роп", "роп", "воп", "", ""],
                                             ["", "", "", "", "", "", ""]]),
        text(60, 160, "Командир батареї капітан ШОСТИЙ Шостий Шостий"),
    ]])
    _statement(os.path.join(root, "05.12.2026", "Альфа РОП-ВОП.xlsx"), {P[1]: {1: "роп"}},
               title="ВІДОМІСТЬ РОП-ВОП за листопад 2026 року")

    check = checker.check_unit_schedules(DAY, root, bchs, _roster())

    assert [(row.unit, row.pib, row.bad_days) for row in check.rows] == [("Браво", P[8], {2})]
    assert [(item["file"], item["reason"]) for item in check.unread] == [
        ("Альфа РОП-ВОП.xlsx", "у ТАБЕЛІ файлів БЧС немає місяця листопад 2026")]


def test_no_tabel_files_means_no_check(folders):
    root, bchs = folders
    _statement(os.path.join(root, "05.12.2026", "Альфа РОП-ВОП.xlsx"), {P[1]: {1: "роп"}})

    check = checker.check_unit_schedules(DAY, root, bchs, _roster())

    assert "немає файлів БЧС з аркушем ТАБЕЛЬ" in check.error


def test_month_of_title_in_any_case():
    assert month_of_text("ВІДОМІСТЬ за ГРУДЕНЬ 2026 р.") == (2026, 12)
    assert month_of_text("з 01 по 31 січня 2027 року") == (2027, 1)
    assert month_of_text("на листопад") == (None, 11)
    assert month_of_text("Командир роти") is None
    # Прізвища, схожі на місяць (реальний випадок - "Березняк" у таблиці), - не місяць.
    assert month_of_text("БЕРЕЗНЯК Петро Петрович, ГРУДЕНЬ Іван Іванович") is None


def _fill(cell):
    return cell.fill.start_color.rgb if cell.fill and cell.fill.fill_type else None


def _merged_with_next_row(ws, cell):
    return f"{cell.coordinate}:{ws.cell(row=cell.row + 1, column=cell.column).coordinate}" in {
        str(area) for area in ws.merged_cells.ranges}


def test_sheet_shows_each_person_as_one_readable_block(folders, tmp_path):
    """Прохання користувача 17.12.2026: підрозділ, звання і ПІБ - в
    об'єднаних клітинках, без колонки "Файл"; замість слова "розбіжність" -
    у чому вона; день без розбіжності - одна зелена клітинка на обидва рядки."""
    root, bchs = folders
    _tabel(os.path.join(bchs, "Альфа БЧС.xlsx"), {P[3]: {1: 100, 2: 100, 3: 170}})
    _statement(os.path.join(root, "05.12.2026", "Альфа РОП-ВОП.xlsx"), {P[3]: {1: "х", 2: "воп", 3: "воп"}})
    output = str(tmp_path / "mis_match.xlsx")

    check = checker.check_unit_schedules(DAY, root, bchs, _roster())
    assert checker.write_unit_schedules_sheet(check, output) == output

    with open(output, "rb") as source:
        ws = openpyxl.load_workbook(io.BytesIO(source.read()))[UNIT_SCHEDULES_SHEET_TITLE]
    header = next(row for row in ws.iter_rows() if row[3].value == "У чому розбіжність")
    assert [cell.value for cell in header[:7]] == ["Підрозділ", "Звання", "ПІБ", "У чому розбіжність", "Джерело",
                                                   "1", "2"]
    top = header[0].row + 1
    cell = lambda row, col: ws.cell(row=row, column=col)  # noqa: E731
    assert (cell(top, 1).value, cell(top, 2).value, cell(top, 3).value) == ("Альфа", "солдат", P[3])
    assert all(_merged_with_next_row(ws, cell(top, col)) for col in (1, 2, 3, 4))
    assert cell(top, 4).value == "2 грудня: «воп» у відомості, а в БЧС 100 замість 170"
    assert (cell(top, 5).value, cell(top + 1, 5).value) == ("Відомість", "БЧС")
    # День 1: "х" і 100 - не розбіжність: одна зелена клітинка, угорі
    # відомість, унизу БЧС.
    assert _merged_with_next_row(ws, cell(top, 6))
    assert cell(top, 6).value == "х\n100" and _fill(cell(top, 6)) == "FFC6EFCE"
    # День 2: розбіжність - дві червоні клітинки.
    assert not _merged_with_next_row(ws, cell(top, 7))
    assert (cell(top, 7).value, cell(top + 1, 7).value) == ("воп", "100")
    assert _fill(cell(top, 7)) == _fill(cell(top + 1, 7)) == "FFFFC7CE"
    assert cell(top, 8).value == "воп\n170" and _fill(cell(top, 8)) == "FFC6EFCE"
    assert ws.freeze_panes == f"F{top}"
    values = [[c.value for c in row] for row in ws.iter_rows()]
    assert ["Файли відомостей"] == [row[0] for row in values if row[0] == "Файли відомостей"]
    summary = next(row for row in values if row[1] == "Альфа РОП-ВОП.xlsx")
    assert summary[0] == "Альфа" and summary[3] == "Альфа БЧС.xlsx"

    # Без людей поза ОБЛІК і БЧС, якщо в терміналі відповіли "ні".
    check.outsiders = [{"unit": "Альфа", "file": "Альфа РОП-ВОП.xlsx", "pib": STRANGER, "marks": 2}]
    assert checker.write_unit_schedules_sheet(check, output, show_outsiders=False) == output
    with open(output, "rb") as source:
        ws = openpyxl.load_workbook(io.BytesIO(source.read()))[UNIT_SCHEDULES_SHEET_TITLE]
    assert STRANGER not in [cell for row in ws.iter_rows(values_only=True) for cell in row]
    assert checker.write_unit_schedules_sheet(check, output) == output
    with open(output, "rb") as source:
        ws = openpyxl.load_workbook(io.BytesIO(source.read()))[UNIT_SCHEDULES_SHEET_TITLE]
    assert STRANGER in [cell for row in ws.iter_rows(values_only=True) for cell in row]

    # Аркуш - лише з розбіжностями (прохання користувача 18.12.2026).
    no_rows = checker.UnitScheduleCheck(DAY)
    no_rows.outsiders = check.outsiders
    no_rows.unread = [{"unit": "Альфа", "file": "Альфа РОП-ВОП.pdf", "reason": "інший місяць"}]
    no_rows.manual = [{"unit": "Альфа", "file": "Альфа РОП-ВОП.pdf", "text": "рядок"}]
    assert checker.write_unit_schedules_sheet(no_rows, output) is None
    assert not os.path.exists(output)


def _row(kind, schedule_values, bchs_values, bad_days, unreadable_days=()):
    return checker.ScheduleRow(unit="Альфа", file="Альфа РОП-ВОП.xlsx", kind=kind, rank="солдат", pib=P[1],
                               schedule_values=schedule_values, bchs_values=bchs_values, bad_days=set(bad_days),
                               unreadable_days=set(unreadable_days), bchs_file="Альфа БЧС.xlsx", source="скан",
                               month=12)


def test_description_says_what_is_wrong_and_when():
    mismatch = _row(checker.MISMATCH, {1: "роп", 2: "роп", 3: "роп", 5: "роп", 6: "х", 7: "?"},
                    {1: "30", 2: "30", 3: "30", 5: "30", 6: "170"}, {1, 2, 3, 5, 6}, {7})
    assert checker.describe(mismatch) == [
        "1–3, 5 грудня: «роп» у відомості, а в БЧС 30 замість 70",
        "6 грудня: у БЧС 170 (ВОП), а у відомості «х»",
        "7 грудня: на скані не прочитано - не звірено",
    ]
    empty = _row(checker.MISMATCH, {4: "тмп"}, {8: "70"}, {4, 8})
    assert checker.describe(empty) == [
        "4 грудня: «тмп» у відомості, а в БЧС порожньо замість 170",
        "8 грудня: у БЧС 70 (РОП), а у відомості порожньо",
    ]
    assert checker.describe(_row(checker.MISSING_IN_BCHS, {1: "воп", 2: "воп"}, {}, {1, 2})) == [
        "Немає в жодному файлі БЧС (ТАБЕЛЬ), а у відомості РОП/ВОП:", "1–2 грудня: «воп» у відомості"]
    assert checker.describe(_row(checker.MISSING_IN_SCHEDULE, {}, {3: "70"}, {3})) == [
        "Немає у відомості підрозділу, а в БЧС РОП/ВОП:", "3 грудня: у БЧС 70 (РОП)"]


def test_commanders_are_told_what_to_fix_without_unread_cells():
    """У повідомленні командирам - лише розбіжності: нечитані клітинки скану
    там не потрібні; відомість, яку не перевірено, - окремим записом."""
    check = checker.UnitScheduleCheck(DAY)
    check.rows = [_row(checker.MISMATCH, {1: "роп", 7: "?"}, {1: "30"}, {1}, {7}),
                  _row(checker.MISSING_IN_SCHEDULE, {}, {3: "70"}, {3})]
    check.unread = [{"unit": "Браво", "file": "Браво РОП-ВОП.pdf", "reason": "інший місяць"}]
    assert checker.message_entries(check) == [
        ("Альфа", P[1], ["1 грудня: «роп» у відомості, а в БЧС 30 замість 70"]),
        ("Альфа", P[1], ["немає у відомості підрозділу, а в БЧС РОП/ВОП:", "3 грудня: у БЧС 70 (РОП)"]),
        ("Браво", "відомість «Браво РОП-ВОП.pdf»", ["не перевірено: інший місяць"]),
    ]
