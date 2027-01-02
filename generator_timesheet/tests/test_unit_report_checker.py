"""Рапорти підрозділів проти рапорту батальйону (вигадані ПІБ і підрозділи)."""

import io
import os
from datetime import date

import openpyxl
import pytest
from docx import Document

import content.bchs_subdivisions as bchs_subdivisions
import content.unit_documents as unit_documents
import content.unit_report_checker as checker
from content.mismatch_workbook import UNIT_REPORTS_SHEET_TITLE
from content.unit_check_sheet import UNIT_CHECK_TAB_COLOR
from content.unit_documents import make_person
from tests.docx_fixtures import ARRIVAL_HEADER, DEPARTURE_HEADER, write_daily_report

UNITS = ("Альфа", "Браво")
DAY = date(2026, 12, 15)
ARRIVED = "ПРИБУЛИ до складу сил та засобів корпусу A0000:"
LEFT = "ВИБУЛИ зі складу сил та засобів корпусу A0000:"
NAMES = {number: f"{word.upper()} {word} {word}" for number, word in enumerate(
    ("Перший", "Другий", "Третій", "Четвертий", "Пятий", "Шостий", "Сьомий", "Восьмий", "Девятий"), start=1)}


@pytest.fixture(autouse=True)
def fake_units(monkeypatch):
    monkeypatch.setattr(unit_documents, "file_subdivision",
                        lambda name, subdivisions=UNITS: bchs_subdivisions.file_subdivision(name, UNITS))
    monkeypatch.setattr(checker, "BCHS_EXPECTED_SUBDIVISIONS", UNITS)


def _roster():
    units = {7: "Браво"}
    return [make_person(pib, units.get(number, "Альфа"), "солдат", "ОБЛІК") for number, pib in NAMES.items()]


def _row(number, pib, day, place="щорічна відпустка"):
    return [str(number), "солдат", pib, "стрілець", day, place]


def _unit_report(folder, name, arrived=(), left=()):
    groups = []
    if arrived:
        groups.append(("1. " + ARRIVED, [(None, ARRIVAL_HEADER, [_row(i, pib, day) for i, (pib, day) in
                                                                  enumerate(arrived, 1)])]))
    if left:
        groups.append(("2. " + LEFT, [(None, DEPARTURE_HEADER, [_row(i, pib, day) for i, (pib, day) in
                                                                 enumerate(left, 1)])]))
    os.makedirs(folder, exist_ok=True)
    return write_daily_report(os.path.join(folder, name), groups=groups)


def _battalion(report_dir, day, arrived=(), left=(), freeform=()):
    groups = []
    if arrived:
        groups.append((ARRIVED, [("З відпустки:", ARRIVAL_HEADER, [_row(i, pib, d) for i, (pib, d) in
                                                                   enumerate(arrived, 1)])]))
    if left:
        groups.append((LEFT, [("У відпустку:", DEPARTURE_HEADER, [_row(i, pib, d) for i, (pib, d) in
                                                                  enumerate(left, 1)])]))
    os.makedirs(report_dir, exist_ok=True)
    return write_daily_report(os.path.join(report_dir, f"{day:%d.%m.%Y} - щоденний рапорт.docx"), groups=groups,
                              freeform_paragraphs=list(freeform))


@pytest.fixture
def folders(tmp_path):
    return str(tmp_path / "report_unit"), str(tmp_path / "report")


def test_unit_report_checked_both_ways(folders):
    unit_root, report_dir = folders
    _battalion(report_dir, date(2026, 12, 14), arrived=[(NAMES[3], "14.12.2026")])
    _battalion(report_dir, DAY,
               arrived=[(NAMES[1], "14.12.2026")],
               left=[(NAMES[2], "13.12.2026"), (NAMES[6], "15.12.2026"), (NAMES[7], "15.12.2026"),
                     (NAMES[8], "14.12.2026")],
               freeform=[f"солдат {NAMES[4]} - уточнюється.", f"солдат {NAMES[9]} госпіталізований."])
    # П'ятий - і в ПРИБУЛИ, і у ВИБУЛИ (прибув до складу сил і вибув з ППД).
    _unit_report(os.path.join(unit_root, "15.12.2026"), "Альфа рапорт.docx",
                 arrived=[(NAMES[1], "14.12.2026"), (NAMES[3], "14.12.2026"), (NAMES[4], "14.12.2026"),
                          (NAMES[5], "15.12.2026")],
                 left=[(NAMES[2], "15.12.2026"), (NAMES[5], "15.12.2026")])
    # Восьмого підрозділ подав напередодні.
    _unit_report(os.path.join(unit_root, "14.12.2026"), "Альфа рапорт.docx", left=[(NAMES[8], "14.12.2026")])

    check = checker.check_unit_reports(DAY, unit_root, report_dir, _roster())

    assert check.error == "" and check.unread == [] and check.manual == []
    found = sorted((row["kind"], row["pib"]) for row in check.mismatches)
    # Перший - та сама дата; Третій - у рапорті батальйону за 14.12;
    # Четвертий - згаданий у тексті; Сьомий - з Браво, чийого рапорту немає;
    # Дев'ятий - розділ "Поза межами...".
    assert found == sorted([
        (checker.OTHER_DATE, NAMES[2]),
        (checker.MISSING_IN_BATTALION, NAMES[5]),
        (checker.MISSING_IN_UNIT, NAMES[6]),
    ])
    other_date = next(row for row in check.mismatches if row["kind"] == checker.OTHER_DATE)
    assert other_date["unit"] == "Альфа" and "15.12.2026" in other_date["unit_side"]
    assert other_date["battalion_side"] == "13.12.2026: У відпустку (ВП)"
    both = next(row for row in check.mismatches if row["pib"] == NAMES[5])["unit_side"].split("\n")
    assert [part.split()[1] for part in both] == ["ПРИБУЛИ", "ВИБУЛИ"]
    assert check.missing_units == ["Браво"]  # рапорт подають усі підрозділи

    # Повідомлення командирам (прохання користувача 18.12.2026): кожна
    # розбіжність і підрозділ без рапорту.
    assert sorted(checker.message_entries(check)) == sorted([
        ("Альфа", NAMES[2], ["інша дата: у рапорті підрозділу вибув 15.12.2026 (щорічна відпустка), "
                             "у рапорті батальйону 13.12.2026: У відпустку (ВП)"]),
        ("Альфа", NAMES[5], ["у рапорті підрозділу прибув 15.12.2026 (щорічна відпустка); вибув 15.12.2026 "
                             "(щорічна відпустка), а в рапорті батальйону цієї зміни немає"]),
        ("Альфа", NAMES[6], ["немає в рапорті підрозділу, а в рапорті батальйону 15.12.2026: У відпустку (ВП)"]),
        ("Браво", "рапорт за 15.12.2026", ["не надійшов"]),
    ])


def test_arrivals_under_a_noun_heading_with_two_dates_are_checked(folders):
    """Реальний рапорт 24.12.2026: "ПРИБУТТЯ в склад сил ..." і колонки "Дата
    вибуття" та "Дата прибуття". Звіряється дата прибуття: Першого батальйон
    подав, Другого - ні."""
    unit_root, report_dir = folders
    _battalion(report_dir, DAY, arrived=[(NAMES[1], "15.12.2026")])
    folder = os.path.join(unit_root, "15.12.2026")
    os.makedirs(folder)
    header = ["№", "Звання", "Прізвище ім'я \nпо батькові", "Посада", "Дата вибуття", "Дата прибуття"]
    write_daily_report(os.path.join(folder, "Альфа рапорт.docx"), groups=[
        ("1. ПРИБУТТЯ в склад сил та засобів корпусу A0000:", [(None, header, [
            [str(number), "солдат", NAMES[number], "стрілець", "15.11.2026", "15.12.2026"] for number in (1, 2)])])])

    check = checker.check_unit_reports(DAY, unit_root, report_dir, _roster())

    assert check.unread == [] and [report.is_read for report in check.reports] == [True]
    assert [(row["pib"], row["kind"], row["unit_changes"]) for row in check.mismatches] == [
        (NAMES[2], checker.MISSING_IN_BATTALION, ["прибув 15.12.2026"])]


def test_only_changes_of_the_chosen_date_are_checked(folders):
    """Рішення користувача 25.12.2026: зміни з іншими датами не звіряються в
    обидва боки (реальні випадки: у рапорті батальйону за 17-те зміна за
    16-те, за 22-ге - за 18-те; щоб їх не бачити, людей доводилось вносити в
    "Ігнорування розбіжностей"). Різні дати однієї зміни, з яких одна -
    обрана, - розбіжність, як і була."""
    unit_root, report_dir = folders
    _battalion(report_dir, DAY,
               arrived=[(NAMES[3], "14.12.2026"), (NAMES[4], "15.12.2026")],
               left=[(NAMES[1], "14.12.2026"), (NAMES[2], "10.12.2026"), (NAMES[6], "15.12.2026")])
    _unit_report(os.path.join(unit_root, "15.12.2026"), "Альфа рапорт.docx",
                 arrived=[(NAMES[5], "14.12.2026"), (NAMES[3], "13.12.2026"), (NAMES[4], "14.12.2026"),
                          (NAMES[8], "15.12.2026")])

    check = checker.check_unit_reports(DAY, unit_root, report_dir, _roster())

    # Перший, Другий (є лише в батальйоні), П'ятий (лише в підрозділі) і
    # Третій (13-те й 14-те) - давніші; Четвертий - 14-те проти 15-го.
    assert sorted((row["kind"], row["pib"]) for row in check.mismatches) == sorted([
        (checker.OTHER_DATE, NAMES[4]), (checker.MISSING_IN_UNIT, NAMES[6]),
        (checker.MISSING_IN_BATTALION, NAMES[8])])


def test_people_of_the_settings_ignore_list_are_not_shown_on_their_days(folders):
    """Таблиця "Ігнорування розбіжностей" НАЛАШТУВАННЯ.xlsx, звірка "Рапорти
    підрозділів": людина не показується, якщо в її період входить дата
    рапортів чи дата зміни в рапорті підрозділу або батальйону (реальний
    випадок: вписано дату з рапорту батальйону, на день раніше за рапорти)."""
    unit_root, report_dir = folders
    _battalion(report_dir, DAY, left=[(NAMES[2], "13.12.2026"), (NAMES[6], "15.12.2026"), (NAMES[3], "15.12.2026")])
    _unit_report(os.path.join(unit_root, "15.12.2026"), "Альфа рапорт.docx",
                 arrived=[(NAMES[5], "15.12.2026"), (NAMES[8], "15.12.2026")], left=[(NAMES[2], "15.12.2026")])
    ignore = [(NAMES[2].lower(), date(2026, 12, 13), date(2026, 12, 13)),  # дата батальйону; регістр не важить
              (NAMES[6], date(2026, 12, 14), date(2026, 12, 16)),  # у рапорті підрозділу людини немає
              (NAMES[8], date(2026, 12, 15), date(2026, 12, 15)),  # дата рапортів і зміни
              (NAMES[5], date(2026, 12, 16), date(2026, 12, 16)),  # інший день - не діє
              (NAMES[3], date(2026, 12, 10), date(2026, 12, 12))]

    check = checker.check_unit_reports(DAY, unit_root, report_dir, _roster(), ignore=ignore)

    assert sorted((row["kind"], row["pib"]) for row in check.mismatches) == sorted([
        (checker.MISSING_IN_BATTALION, NAMES[5]), (checker.MISSING_IN_UNIT, NAMES[3])])


def test_freeform_change_matches_any_of_its_dates(folders):
    """Абзац "Поза межами ..." рапорту підрозділу: "15.12 закінчив ВЛК,
    16.12 вибув у відпустку" - рапорт батальйону з подією на будь-яку з цих
    дат не дає розбіжності; іншої дати там немає - "інша дата". Абзац
    звіряється, якщо обрана дата - хоч одна з його дат."""
    unit_root, report_dir = folders
    _battalion(report_dir, DAY, left=[(NAMES[2], "15.12.2026"), (NAMES[3], "12.12.2026")])
    folder = os.path.join(unit_root, "15.12.2026")
    os.makedirs(folder)
    write_daily_report(os.path.join(folder, "Альфа рапорт.docx"), freeform_paragraphs=[
        f"солдат {NAMES[2]} 15.12.2026 закінчив ВЛК, 16.12.2026 вибув у відпустку для лікування.",
        f"солдат {NAMES[3]} 15.12.2026 вибув у відпустку.",
        f"солдат {NAMES[4]} 15.12.2026 закінчив ВЛК, 16.12.2026 вибув у відпустку для лікування.",
        f"солдат {NAMES[5]} 13.12.2026 закінчив ВЛК, 14.12.2026 вибув у відпустку для лікування."])

    check = checker.check_unit_reports(DAY, unit_root, report_dir, _roster())

    assert [(row["kind"], row["pib"]) for row in check.mismatches] == [
        (checker.OTHER_DATE, NAMES[3]), (checker.MISSING_IN_BATTALION, NAMES[4])]
    assert check.mismatches[0]["unit_brief"] == "15.12.2026 (вибув у відпустку)"


def test_no_battalion_report_means_no_check(folders):
    unit_root, report_dir = folders
    _unit_report(os.path.join(unit_root, "15.12.2026"), "Альфа рапорт.docx", arrived=[(NAMES[1], "14.12.2026")])

    check = checker.check_unit_reports(DAY, unit_root, report_dir, _roster())

    assert "Немає рапорту батальйону за 15.12.2026" in check.error
    assert check.reports == [] and check.mismatches == []


def test_no_unit_reports_for_the_day(folders):
    unit_root, report_dir = folders
    _battalion(report_dir, DAY, arrived=[(NAMES[1], "14.12.2026")])

    check = checker.check_unit_reports(DAY, unit_root, report_dir, _roster())

    assert "Немає рапортів підрозділів за 15.12.2026" in check.error


def test_unread_report_is_listed_and_not_checked_backwards(folders):
    unit_root, report_dir = folders
    _battalion(report_dir, DAY, left=[(NAMES[6], "15.12.2026")])
    folder = os.path.join(unit_root, "15.12.2026")
    os.makedirs(folder)
    document = Document()
    document.add_paragraph("Привіт")
    document.save(os.path.join(folder, "Альфа рапорт.docx"))

    check = checker.check_unit_reports(DAY, unit_root, report_dir, _roster())

    assert [item["file"] for item in check.unread] == ["Альфа рапорт.docx"]
    assert check.mismatches == []
    # Командиру - що його рапорт не перевірено і чому.
    assert checker.message_entries(check)[0] == (
        "Альфа", "рапорт «Альфа рапорт.docx»", [f"не перевірено: {check.unread[0]['reason']}"])


def test_sheet_written_into_shared_book_and_dropped_when_clean(folders, tmp_path):
    """Аркуш - лише коли є розбіжності (прохання користувача 18.12.2026):
    самі непрочитані файли, підрозділи без рапорту чи рядки для ручної
    перевірки аркуша не дають."""
    unit_root, report_dir = folders
    _battalion(report_dir, DAY, arrived=[(NAMES[1], "14.12.2026")])
    _unit_report(os.path.join(unit_root, "15.12.2026"), "Альфа рапорт.docx",
                 arrived=[(NAMES[1], "14.12.2026"), (NAMES[5], "15.12.2026")])
    _unit_report(os.path.join(unit_root, "14.12.2026"), "Браво рапорт.docx")
    output = str(tmp_path / "output" / "mis_match.xlsx")
    os.makedirs(os.path.dirname(output))

    check = checker.check_unit_reports(DAY, unit_root, report_dir, _roster())
    assert checker.write_unit_reports_sheet(check, output) == output

    with open(output, "rb") as source:  # не тримати файл відкритим
        wb = openpyxl.load_workbook(io.BytesIO(source.read()))
    assert wb.sheetnames == [UNIT_REPORTS_SHEET_TITLE]
    values = [cell for row in wb.active.iter_rows(values_only=True) for cell in row if cell]
    # Простими словами (прохання користувача 22.12.2026): що не так і що в
    # кожному з рапортів; підрозділ без рапорту - у підсумку вгорі.
    header = next(row for row in wb.active.iter_rows(values_only=True) if "Що не так" in row)
    assert header[3:5] == ("ПІБ", "Що не так")
    row = next(row for row in wb.active.iter_rows(values_only=True) if row[3] == NAMES[5])
    assert row[4:7] == ("Немає в рапорті батальйону", "прибув 15.12.2026 (щорічна відпустка)", "немає")
    assert any("Без рапорту за 15.12.2026: Браво" in str(value) for value in values)
    # Лише різниця (рішення користувача 29.12.2026): без таблиці рапортів, що
    # надійшли, і без колонки "Ігнорувати".
    assert "Рапорти, що надійшли" not in values and "Ігнорувати" not in values
    assert not wb.active.data_validations.dataValidation
    assert not any("Ігнорувати" in str(value) for value in values)
    # Прохання користувача 30.12.2026: ярлик - окремим кольором, фільтр - на
    # шапці розбіжностей.
    top = next(cell.row for row in wb.active.iter_rows() for cell in row if cell.value == "Що не так")
    assert wb.active.sheet_properties.tabColor.rgb.endswith(UNIT_CHECK_TAB_COLOR)
    assert wb.active.auto_filter.ref == f"A{top}:H{top + 1}"

    clean = checker.UnitReportCheck(DAY)
    clean.missing_units = ["Браво"]
    clean.unread = [{"unit": "Альфа", "file": "Альфа рапорт.docx", "reason": "на скані не знайдено розділів"}]
    clean.manual = [{"unit": "Альфа", "file": "Альфа рапорт.docx", "text": "нерозпізнаний рядок"}]
    assert checker.write_unit_reports_sheet(clean, output) is None
    assert not os.path.exists(output)


def test_scan_rows_of_earlier_dates_are_not_asked_to_check(folders, monkeypatch):
    """Рішення користувача 29.12.2026: за обрану дату - лише те, що її
    стосується. Нерозпізнаний рядок скану з давнішою датою не про цей день."""
    unit_root, report_dir = folders
    _battalion(report_dir, DAY, arrived=[(NAMES[1], "15.12.2026")])
    _unit_report(os.path.join(unit_root, "15.12.2026"), "Альфа рапорт.docx", arrived=[(NAMES[1], "15.12.2026")])
    rows = ["рядок за 14.12.2026", "рядок за 15.12.2026", "вибув 10.12.2026, прибув 15.12.2026", "рядок без дати"]
    read = checker.read_unit_report

    def with_manual_rows(path, people, cache_dir=None):
        report = read(path, people, cache_dir=cache_dir)
        report.manual_rows.extend(rows)
        return report

    monkeypatch.setattr(checker, "read_unit_report", with_manual_rows)

    check = checker.check_unit_reports(DAY, unit_root, report_dir, _roster())

    assert [item["text"] for item in check.manual] == rows[1:]

