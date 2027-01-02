"""Відомості РОП-ВОП підрозділів проти ТАБЕЛЬ файлів БЧС (вигадані ПІБ і
підрозділи)."""

import io
import os
from datetime import date, datetime, timedelta

import openpyxl
import pytest
from openpyxl import Workbook

import content.bchs_subdivisions as bchs_subdivisions
import content.unit_documents as unit_documents
import content.unit_schedule_checker as checker
from content.mismatch_workbook import UNIT_SCHEDULES_SHEET_TITLE
from content.unit_check_sheet import UNIT_CHECK_TAB_COLOR
from content.unit_documents import make_person
from content.unit_schedule_reader import UnitSchedule, month_of_text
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


def _unit_folder(root):
    return os.path.join(root, f"{DAY:%d.%m.%Y}")


def test_excel_statement_checked_both_ways(folders):
    root, bchs = folders
    _tabel(os.path.join(bchs, "Альфа БЧС.xlsx"), {
        P[1]: {5: 70}, P[2]: {5: 170}, P[3]: {5: 100}, P[4]: {5: 170}, P[6]: {5: 30}, P[7]: {5: 70}})
    _statement(os.path.join(_unit_folder(root), "Альфа РОП-ВОП.xlsx"), {
        P[1]: {5: "роп"}, P[2]: {5: "тмп"}, P[3]: {5: "воп"}, P[4]: {5: "х"}, P[5]: {5: "воп"}, P[6]: {},
        STRANGER: {5: "роп"}})

    check = checker.check_unit_schedules(DAY, root, bchs, _roster())

    assert check.error == "" and check.unread == [] and check.manual == []
    assert [(row.kind, row.pib, row.mark, row.value) for row in check.rows] == [
        (checker.MISMATCH, P[3], "воп", "100"),
        (checker.MISMATCH, P[4], "х", "170"),
        (checker.MISSING_IN_BCHS, P[5], "воп", ""),
        (checker.MISSING_IN_SCHEDULE, P[7], "", "70"),
    ]
    assert {(row.unit, row.file, row.rank, row.source) for row in check.rows} == {
        ("Альфа", "Альфа РОП-ВОП.xlsx", "солдат", "текст")}
    assert [(item["pib"], item["mark"]) for item in check.outsiders] == [(STRANGER, "роп")]

    # Повідомлення командирам (прохання користувача 18.12.2026); людей, яких
    # немає ні в ОБЛІК, ні в БЧС, - лише якщо так відповіли в терміналі.
    entries = checker.message_entries(check)
    assert entries == [
        ("Альфа", P[3], ["«воп» у відомості, а в БЧС 100 замість 170"]),
        ("Альфа", P[4], ["у БЧС 170 (ВОП), а у відомості «х»"]),
        ("Альфа", P[5], ["немає в жодному файлі БЧС (ТАБЕЛЬ), а у відомості «воп»"]),
        ("Альфа", P[7], ["немає у відомості підрозділу, а в БЧС 70 (РОП)"]),
    ]
    assert checker.message_entries(check, with_outsiders=True) == entries + [
        ("Альфа", STRANGER, [checker.OUTSIDER_ISSUE])]


def test_only_the_chosen_date_is_checked(folders, tmp_path):
    """Рішення користувача 25.12.2026 (реальний випадок: розбіжність чотирьох
    людей за 4-те верталась у звірках за 15-те ... 24-те, і їх довелось
    вносити в "Ігнорування розбіжностей"): розбіжності інших днів місяця -
    минулих і наступних - не показуються ніде."""
    root, bchs = folders
    _tabel(os.path.join(bchs, "Альфа БЧС.xlsx"), {
        P[1]: {4: 30, 5: 170, 6: 30}, P[2]: {4: 170, 5: 100}, P[7]: {4: 170, 5: 30, 6: 170}})
    _statement(os.path.join(_unit_folder(root), "Альфа РОП-ВОП.xlsx"), {
        P[1]: {4: "воп", 5: "воп", 6: "воп"},  # 4-го і 6-го в БЧС 30
        P[2]: {4: "х"},  # 4-го в БЧС 170
        P[5]: {4: "воп"},  # в БЧС немає, але 5-го й у відомості порожньо
        STRANGER: {4: "роп"}})

    check = checker.check_unit_schedules(DAY, root, bchs, _roster())

    assert check.rows == [] and check.outsiders == [] and check.unread == [] and check.manual == []
    assert checker.message_entries(check, with_outsiders=True) == []
    assert checker.write_unit_schedules_sheet(check, str(tmp_path / "mis_match.xlsx")) is None
    # Та сама відомість у звірці за 4-те - розбіжності саме 4-го.
    fourth = DAY - timedelta(days=1)
    os.rename(_unit_folder(root), os.path.join(root, f"{fourth:%d.%m.%Y}"))
    assert [row.pib for row in checker.check_unit_schedules(fourth, root, bchs, _roster()).rows] == [
        P[1], P[2], P[5], P[7]]


def test_people_of_the_settings_ignore_list_are_not_checked_on_the_chosen_date(folders):
    """Таблиця "Ігнорування розбіжностей" НАЛАШТУВАННЯ.xlsx, звірка "Відомості
    підрозділів": діє, якщо обрана дата - у періоді людини."""
    root, bchs = folders
    _tabel(os.path.join(bchs, "Альфа БЧС.xlsx"), {P[3]: {5: 100}, P[4]: {5: 170}, P[7]: {5: 70}})
    _statement(os.path.join(_unit_folder(root), "Альфа РОП-ВОП.xlsx"), {
        P[3]: {5: "воп"}, P[4]: {5: "х"}, P[5]: {5: "воп"}, STRANGER: {5: "роп"}})
    december = date(2026, 12, 1)
    ignore = [(P[3].lower(), DAY, DAY), (P[5], december, date(2026, 12, 31)), (P[7], DAY, DAY), (STRANGER, DAY, DAY),
              (P[4], december, DAY - timedelta(days=1))]  # період уже минув - не діє

    check = checker.check_unit_schedules(DAY, root, bchs, _roster(), ignore=ignore)

    assert [row.pib for row in check.rows] == [P[4]] and check.outsiders == []


def test_pdf_statement_and_statement_of_another_month(folders):
    root, bchs = folders
    _tabel(os.path.join(bchs, "Браво БЧС.xlsx"), {P[8]: {4: 170, 5: 170}})
    header = ["№", "Прізвище, ім'я, по батькові"] + [f"{day:02d}" for day in range(1, 6)]
    make_pdf(os.path.join(_unit_folder(root), "Браво відомість.pdf"), [[
        text(60, 40, "ВІДОМІСТЬ особового складу на РОП-ВОП за грудень 2026 року"),
        table(40, 80, [25, 200] + [40] * 5, [header, ["1", P[8], "", "", "", "роп", "роп"],
                                             ["", "", "", "", "", "", ""]]),
        text(60, 160, "Командир батареї капітан ШОСТИЙ Шостий Шостий"),
    ]])
    _statement(os.path.join(_unit_folder(root), "Альфа РОП-ВОП.xlsx"), {P[1]: {5: "роп"}},
               title="ВІДОМІСТЬ РОП-ВОП за листопад 2026 року")

    check = checker.check_unit_schedules(DAY, root, bchs, _roster())

    assert [(row.unit, row.pib, row.mark, row.value) for row in check.rows] == [("Браво", P[8], "роп", "170")]
    reason = "це відомість за листопад 2026, а звіряється 05.12.2026"
    assert [(item["file"], item["reason"]) for item in check.unread] == [("Альфа РОП-ВОП.xlsx", reason)]
    assert ("Альфа", "відомість «Альфа РОП-ВОП.xlsx»", [f"не перевірено: {reason}"]) in checker.message_entries(check)


def test_statement_not_filled_for_the_chosen_date_is_one_remark(folders):
    """Підрозділ надіслав відомість, не заповнивши обраної дати, а в БЧС люди
    на РОП/ВОП є: один запис, що відомість не заповнено, а не розбіжність у
    кожної людини. У БЧС на РОП/ВОП нікого - порожній день правильний."""
    root, bchs = folders
    statement = os.path.join(_unit_folder(root), "Альфа РОП-ВОП.xlsx")
    _tabel(os.path.join(bchs, "Альфа БЧС.xlsx"), {P[1]: {4: 170, 5: 170}, P[2]: {5: 30}, P[7]: {5: 70}})
    _statement(statement, {P[1]: {4: "воп"}, P[2]: {}})

    check = checker.check_unit_schedules(DAY, root, bchs, _roster())

    assert check.rows == [] and [item["reason"] for item in check.unread] == [
        "у відомості немає жодної позначки за 05.12.2026 (останній заповнений день - 4), а в БЧС на РОП/ВОП - "
        "2 людини"]

    _statement(statement, {P[1]: {5: "х"}, P[2]: {}})  # заповнено: "х" - теж позначка
    assert [row.pib for row in checker.check_unit_schedules(DAY, root, bchs, _roster()).rows] == [P[1], P[7]]

    _tabel(os.path.join(bchs, "Альфа БЧС.xlsx"), {P[1]: {4: 170, 5: 30}, P[2]: {5: 30}})
    _statement(statement, {P[1]: {4: "воп"}, P[2]: {}})
    check = checker.check_unit_schedules(DAY, root, bchs, _roster())
    assert check.rows == [] and check.unread == []


def test_tabel_empty_on_the_chosen_date_is_one_remark(folders):
    """Файл БЧС підрозділу за обрану дату ще не заповнено - не "порожньо
    замість 170" у кожного."""
    root, bchs = folders
    _tabel(os.path.join(bchs, "Альфа БЧС.xlsx"), {P[1]: {4: 170}, P[2]: {4: 170}})
    _tabel(os.path.join(bchs, "Браво БЧС.xlsx"), {P[8]: {5: 30}})
    _statement(os.path.join(_unit_folder(root), "Альфа РОП-ВОП.xlsx"), {P[1]: {5: "воп"}, P[2]: {5: "воп"}})

    check = checker.check_unit_schedules(DAY, root, bchs, _roster())

    assert check.rows == []
    assert [item["reason"] for item in check.unread] == ["у ТАБЕЛІ файлу БЧС Альфа БЧС.xlsx за 05.12.2026 порожньо"]


def test_person_with_an_empty_day_is_not_a_person_missing_from_bchs(folders):
    root, bchs = folders
    _tabel(os.path.join(bchs, "Альфа БЧС.xlsx"), {P[1]: {4: 170}, P[2]: {5: 30}})
    _statement(os.path.join(_unit_folder(root), "Альфа РОП-ВОП.xlsx"), {P[1]: {5: "воп"}})

    [row] = checker.check_unit_schedules(DAY, root, bchs, _roster()).rows

    assert (row.kind, checker.describe(row)) == (checker.MISMATCH,
                                                 "«воп» у відомості, а в БЧС порожньо замість 170")


def test_unreadable_scan_cell_of_the_date_is_for_manual_check(folders, monkeypatch):
    """Нечитана клітинка скану - не розбіжність: ПІБ - у рядках для ручної
    перевірки, з тим, що в БЧС. Нечитані клітинки інших днів не заважають."""
    root, bchs = folders
    _tabel(os.path.join(bchs, "Альфа БЧС.xlsx"), {P[1]: {5: 170}, P[2]: {5: 170}})
    path = os.path.join(_unit_folder(root), "Альфа РОП-ВОП.pdf")
    open(path, "wb").close()
    first, second = (make_person(P[number]).key for number in (1, 2))
    monkeypatch.setattr(checker, "read_unit_schedule", lambda *_args, **_kwargs: UnitSchedule(
        path, unit="Альфа", method="скан", people={key: {"pib": pib, "rank": ""} for key, pib in
                                                   ((first, P[1]), (second, P[2]))},
        marks={(second, 5): "воп"}, unreadable={(first, 5), (second, 4)}))

    check = checker.check_unit_schedules(DAY, root, bchs, _roster())

    assert check.rows == [] and check.unread == []
    assert check.manual == [{"unit": "Альфа", "file": "Альфа РОП-ВОП.pdf",
                             "text": f"{P[1]} - позначку за 05.12.2026 на скані не прочитано (у БЧС 170)"}]


def test_no_tabel_files_means_no_check(folders):
    root, bchs = folders
    _statement(os.path.join(_unit_folder(root), "Альфа РОП-ВОП.xlsx"), {P[1]: {5: "роп"}})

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


def _sheet(path):
    with open(path, "rb") as source:  # не тримати файл відкритим
        return openpyxl.load_workbook(io.BytesIO(source.read()))[UNIT_SCHEDULES_SHEET_TITLE]


def test_sheet_shows_each_person_in_one_row(folders, tmp_path):
    """Одна дата - один рядок на людину: у чому розбіжність словами, а поруч -
    що у відомості і що в БЧС (порожньо чи людини немає - сірим)."""
    root, bchs = folders
    _tabel(os.path.join(bchs, "Альфа БЧС.xlsx"), {P[3]: {5: 100}, P[4]: {5: 170}, P[7]: {5: 170}})
    _tabel(os.path.join(bchs, "Браво БЧС.xlsx"), {P[8]: {5: 30}})
    _statement(os.path.join(_unit_folder(root), "Альфа РОП-ВОП.xlsx"), {
        P[3]: {5: "воп"}, P[4]: {4: "воп"}, P[5]: {5: "роп"}, P[8]: {5: "воп"}})
    output = str(tmp_path / "mis_match.xlsx")

    check = checker.check_unit_schedules(DAY, root, bchs, _roster())
    assert checker.write_unit_schedules_sheet(check, output) == output

    ws = _sheet(output)
    assert ws["A1"].value == "Відомості РОП-ВОП підрозділів за 05.12.2026"
    header = next(row for row in ws.iter_rows(max_col=8) if row[4].value == "У чому розбіжність")
    assert [cell.value for cell in header] == ["№", "Підрозділ", "Звання", "ПІБ", "У чому розбіжність",
                                               "У відомості", "У БЧС", "Файл відомості"]
    top = header[0].row + 1
    own_file = "Альфа РОП-ВОП.xlsx (текст)"
    assert [[cell.value for cell in row] for row in ws.iter_rows(min_row=top, max_row=top + 4, max_col=8)] == [
        [1, "Альфа", "солдат", P[3], "«воп» у відомості, а в БЧС 100 замість 170", "воп", "100", own_file],
        [2, "Альфа", "солдат", P[4], "У БЧС 170 (ВОП), а у відомості порожньо", "порожньо", "170", own_file],
        [3, "Альфа", "солдат", P[5], "Немає в жодному файлі БЧС (ТАБЕЛЬ), а у відомості «роп»", "роп", "немає",
         own_file],
        # ТАБЕЛЬ узято з файлу іншого підрозділу - видно, з якого.
        [4, "Альфа", "солдат", P[8], "«воп» у відомості, а в БЧС 30 замість 170", "воп", "30",
         own_file + "\nБЧС: Браво БЧС.xlsx"],
        [5, "Альфа", "солдат", P[7], "Немає у відомості підрозділу, а в БЧС 170 (ВОП)", "немає", "170", own_file],
    ]
    assert _fill(ws.cell(row=top, column=5)) == "FFF4CCCC"
    grey = ws.cell(row=top + 1, column=6).font.color.rgb
    assert grey == ws.cell(row=top + 2, column=7).font.color.rgb == "FF7F7F7F"
    assert ws.cell(row=top, column=6).font.b and ws.cell(row=top, column=7).font.b
    # Лише різниця (рішення користувача 29.12.2026): без таблиці відомостей, що
    # надійшли, і без колонки "Ігнорувати".
    values = [value for row in ws.iter_rows(values_only=True) for value in row]
    assert "Відомості, що надійшли" not in values and not ws.data_validations.dataValidation
    assert not any("Ігнорувати" in str(value) for value in values)
    # Прохання користувача 30.12.2026: ярлик - окремим кольором, фільтр - на
    # шапці розбіжностей.
    assert ws.sheet_properties.tabColor.rgb.endswith(UNIT_CHECK_TAB_COLOR)
    assert ws.auto_filter.ref == f"A{header[0].row}:H{top + 4}"


def test_sheet_is_written_only_with_mismatches_and_people_outside_when_asked(tmp_path):
    output = str(tmp_path / "mis_match.xlsx")
    check = checker.UnitScheduleCheck(DAY)
    check.rows = [_row(checker.MISMATCH, "воп", "100")]
    check.outsiders = [{"unit": "Альфа", "file": "Альфа РОП-ВОП.xlsx", "pib": STRANGER, "mark": "роп"}]

    # Без людей поза ОБЛІК і БЧС, якщо в терміналі відповіли "ні".
    for show in (False, True):
        assert checker.write_unit_schedules_sheet(check, output, show_outsiders=show) == output
        assert (STRANGER in [cell for row in _sheet(output).iter_rows(values_only=True) for cell in row]) == show

    # Аркуш - лише з розбіжностями (прохання користувача 18.12.2026) чи з
    # людьми, яких немає ні в ОБЛІК, ні в БЧС, якщо їх просили показати:
    # окремого файлу повідомлень немає (29.12.2026), більше їх не буде ніде.
    no_rows = checker.UnitScheduleCheck(DAY)
    no_rows.outsiders = check.outsiders
    no_rows.unread = [{"unit": "Альфа", "file": "Альфа РОП-ВОП.pdf", "reason": "інший місяць"}]
    no_rows.manual = [{"unit": "Альфа", "file": "Альфа РОП-ВОП.pdf", "text": "рядок"}]
    assert checker.write_unit_schedules_sheet(no_rows, output) == output
    assert STRANGER in [cell for row in _sheet(output).iter_rows(values_only=True) for cell in row]
    assert checker.write_unit_schedules_sheet(no_rows, output, show_outsiders=False) is None
    assert not os.path.exists(output)


def _row(kind, mark="", value=""):
    return checker.ScheduleRow(unit="Альфа", file="Альфа РОП-ВОП.xlsx", kind=kind, rank="солдат", pib=P[1],
                               mark=mark, value=value, bchs_file="Альфа БЧС.xlsx", source="скан")


@pytest.mark.parametrize("row, description", [
    (_row(checker.MISMATCH, "роп", "30"), "«роп» у відомості, а в БЧС 30 замість 70"),
    (_row(checker.MISMATCH, "тмп"), "«тмп» у відомості, а в БЧС порожньо замість 170"),
    (_row(checker.MISMATCH, "х", "170"), "у БЧС 170 (ВОП), а у відомості «х»"),
    (_row(checker.MISMATCH, "", "70"), "у БЧС 70 (РОП), а у відомості порожньо"),
    (_row(checker.MISSING_IN_BCHS, "воп"), "немає в жодному файлі БЧС (ТАБЕЛЬ), а у відомості «воп»"),
    (_row(checker.MISSING_IN_SCHEDULE, "", "70"), "немає у відомості підрозділу, а в БЧС 70 (РОП)"),
], ids=["other-value", "empty-in-bchs", "crossed-out", "empty-in-statement", "not-in-bchs", "not-in-statement"])
def test_description_says_what_is_wrong(row, description):
    assert checker.describe(row) == description


def test_commanders_are_told_what_to_fix_without_unread_cells():
    """У повідомленні командирам - лише розбіжності: рядки для ручної
    перевірки там не потрібні; відомість, яку не перевірено, - окремим
    записом. Дата - в заголовку розділу."""
    check = checker.UnitScheduleCheck(DAY)
    check.rows = [_row(checker.MISMATCH, "роп", "30")]
    check.manual = [{"unit": "Альфа", "file": "Альфа РОП-ВОП.pdf", "text": f"{P[2]} - позначку не прочитано"}]
    check.unread = [{"unit": "Браво", "file": "Браво РОП-ВОП.pdf", "reason": "інший місяць"}]
    assert checker.message_entries(check) == [
        ("Альфа", P[1], ["«роп» у відомості, а в БЧС 30 замість 70"]),
        ("Браво", "відомість «Браво РОП-ВОП.pdf»", ["не перевірено: інший місяць"]),
    ]
    assert checker.MESSAGE_HEADER.format(day=DAY) == (
        "Командири підрозділів нижчевказаних перевірте відомості РОП/ВОП за 05.12.2026 (звірено з ТАБЕЛЕМ файлів "
        "БЧС):")


def test_scan_rows_marked_only_on_other_days_are_not_asked_to_check(folders, monkeypatch):
    """Рішення користувача 29.12.2026: за обрану дату - лише те, що її
    стосується. Невпізнаний рядок скану з позначками за інші дні не про неї."""
    root, bchs = folders
    _tabel(os.path.join(bchs, "Альфа БЧС.xlsx"), {P[1]: {5: 70}})
    _statement(os.path.join(_unit_folder(root), "Альфа РОП-ВОП.xlsx"), {P[1]: {5: "роп"}})
    read = checker.read_unit_schedule

    def with_manual_rows(path, people, cache_dir=None, units_by_key=None):
        schedule = read(path, people, cache_dir=cache_dir, units_by_key=units_by_key)
        schedule.manual_rows.extend([("рядок за 1-2 число", {1, 2}), ("рядок за 4-5 число", {4, 5})])
        return schedule

    monkeypatch.setattr(checker, "read_unit_schedule", with_manual_rows)

    check = checker.check_unit_schedules(DAY, root, bchs, _roster())

    assert [item["text"] for item in check.manual] == ["рядок за 4-5 число"]

