from datetime import date, datetime

import pytest
from book61_fixtures import write_full_book61
from cvs_fixtures import (
    CAPTIVITY_SHEET, KILLED_SHEET, MEDICAL_SHEET, MISSING_SHEET, VLK_SHEET, ZVFN_SHEET, write_cvs,
)
from openpyxl import Workbook

from constants import ADDON_NON_COMBAT_TREATMENT_STATUS, ADDON_ONE_OF_STATUSES
import content.addon_reader as ar
import content.cvs_reader as cr
from content.addon_reader import load_addon_workbook


@pytest.fixture(autouse=True)
def _own_unit(monkeypatch):
    monkeypatch.setattr(ar, "OWN_MILITARY_UNIT_CODES", frozenset({"0000"}))


def _records(tmp_path, rows_by_sheet):
    wb = load_addon_workbook(write_cvs(tmp_path / "cvs.xlsx", rows_by_sheet))
    return [
        (r["pib_raw"], r["status"], r["start_date"], r["end_date"], r["source_sheet"], r["arrival_date"])
        for r in cr.read_all_period_records(wb, "cvs")
    ]


def test_vlk_runs_from_the_passing_date_to_the_document_date(tmp_path):
    """Реальний випадок, підтверджений користувачем: "Дата проходження ВЛК"
    14.10, документ "від 20.10.2026" - ВЛК закінчилась 20.10. Лише одна з
    дат (на реальних даних колонку майже ніколи не заповнюють - дата в тексті
    документа після "від", буває й одруківка "віл") чи документ, старіший за
    початок, - один день. Дата проходження без жодного документа - ВЛК ще
    триває (test_vlk_with_an_empty_document_cell_is_still_going_on)."""
    records = _records(tmp_path, {VLK_SHEET: [
        [1, "ПЕРШИЙ Перший Перший", "матрос", datetime(2026, 9, 1), datetime(2026, 10, 3), "№1 від 05.10.2026", "придатний"],
        [2, "ДРУГИЙ Другий Другий", "матрос", datetime(2026, 9, 1), None, "ВЛК: 2026-1004-1 від 04.10.2026", "придатний"],
        [3, "ТРЕТІЙ Третій Третій", "матрос", datetime(2026, 9, 1), None, "№2026-1230-1 віл 06.10.2026", "придатний"],
        [4, "ЧЕТВЕРТИЙ Четвертий Четвертий", "матрос", datetime(2026, 9, 1), None, "Направлення: 155", None],
        [5, "П'ЯТИЙ П'ятий П'ятий", "матрос", datetime(2026, 9, 1), datetime(2026, 10, 7), "№2 від 01.09.2026", None],
        [6, "ШОСТИЙ Шостий Шостий", "матрос", datetime(2026, 9, 1), datetime(2026, 10, 8), None, None],
    ]})
    assert records == [
        ("ПЕРШИЙ Перший Перший", "ВЛК", date(2026, 10, 3), date(2026, 10, 5), "ВЛК", date(2026, 10, 5)),
        ("ДРУГИЙ Другий Другий", "ВЛК", date(2026, 10, 4), date(2026, 10, 4), "ВЛК", date(2026, 10, 4)),
        ("ТРЕТІЙ Третій Третій", "ВЛК", date(2026, 10, 6), date(2026, 10, 6), "ВЛК", date(2026, 10, 6)),
        ("П'ЯТИЙ П'ятий П'ятий", "ВЛК", date(2026, 10, 7), date(2026, 10, 7), "ВЛК", date(2026, 10, 7)),
        ("ШОСТИЙ Шостий Шостий", "ВЛК", date(2026, 10, 8), None, "ВЛК", None),
    ]


def test_vlk_with_an_empty_document_cell_is_still_going_on(tmp_path):
    """Рішення користувача 23.12.2026, реальний випадок: "Дата проходження
    ВЛК" 10.11, клітинки документа й "Рішення влк" порожні - людина з ВЛК ще
    не прибула, а звірка з 30.11 щодня писала "немає запису на аркуші ВЛК".
    Текст без дати ("Стаціонар" - людину під час ВЛК поклали до шпиталю) чи
    рішення ВЛК без документа - ВЛК один день."""
    records = _records(tmp_path, {VLK_SHEET: [
        [1, "ПЕРШИЙ Перший Перший", "матрос", datetime(2026, 11, 5), datetime(2026, 11, 10), None, None],
        [2, "ДРУГИЙ Другий Другий", "матрос", datetime(2026, 11, 5), datetime(2026, 11, 10), "  ", None],
        [3, "ТРЕТІЙ Третій Третій", "матрос", datetime(2026, 9, 1), datetime(2026, 9, 4), "Стаціонар ", None],
        [4, "ЧЕТВЕРТИЙ Четвертий Четвертий", "матрос", datetime(2026, 9, 1), datetime(2026, 9, 7), None, "придатний"],
    ]})
    assert records == [
        ("ПЕРШИЙ Перший Перший", "ВЛК", date(2026, 11, 10), None, "ВЛК", None),
        ("ДРУГИЙ Другий Другий", "ВЛК", date(2026, 11, 10), None, "ВЛК", None),
        ("ТРЕТІЙ Третій Третій", "ВЛК", date(2026, 9, 4), date(2026, 9, 4), "ВЛК", date(2026, 9, 4)),
        ("ЧЕТВЕРТИЙ Четвертий Четвертий", "ВЛК", date(2026, 9, 7), date(2026, 9, 7), "ВЛК", date(2026, 9, 7)),
    ]


def test_zvfn_is_a_period_between_start_and_end(tmp_path):
    records = _records(tmp_path, {ZVFN_SHEET: [
        [1, "ПЕРШИЙ Перший Перший", datetime(2026, 10, 2), datetime(2026, 10, 9), "№5", None],
        [2, "ДРУГИЙ Другий Другий", None, datetime(2026, 10, 9), "№6", None],
    ]})
    assert records == [("ПЕРШИЙ Перший Перший", "ЗВФН", date(2026, 10, 2), date(2026, 10, 9), ZVFN_SHEET.strip(), None)]


def test_medical_status_depends_on_the_facility_and_the_kind(tmp_path):
    """map: заклад власної частини - ЛМР. Інакше за рішенням користувача: бойове й "після полону" - БПШП; НЕ бойове (соматика,
    травмування, "... не бойове" - раніше хибно БПШП) - будь-який з
    ШП/ЛМР/ВПСЗ; "поранення" без уточнення - БПШП; незнайоме - не
    звіряється. Дата виписки - день прибуття."""
    def row(name, kind, facility, start, end):
        return [None, 1, "Підрозділ1", "матрос", name, kind, start, facility, "№1", end]

    start, end = datetime(2026, 10, 1), datetime(2026, 10, 4)
    records = _records(tmp_path, {MEDICAL_SHEET: [
        row("ПЕРШИЙ Перший Перший", "соматика ", "військова частина А0000", start, end),
        row("ДРУГИЙ Другий Другий", "поранення", "Лікарня", datetime(2026, 10, 2), datetime(2026, 10, 5)),
        row("ТРЕТІЙ Третій Третій", "травмування бойове", "Лікарня", datetime(2026, 10, 2), None),
        row("ЧЕТВЕРТИЙ Четвертий Четвертий", "травмування", "військова частина A0001", datetime(2026, 10, 3), "виписка 06.10.2026"),
        row("П'ЯТИЙ П'ятий П'ятий", "соматика", "Лікарня", "надійшов 03.10.2026", datetime(2026, 10, 7)),
        row("ШОСТИЙ Шостий Шостий", "після полону", "Лікарня", start, end),
        row("СЬОМИЙ Сьомий Сьомий", "травмування не бойове", "Лікарня", start, end),
        row("ВОСЬМИЙ Восьмий Восьмий", "поранення не бойове", "Лікарня", start, end),
        row("ДЕВ'ЯТИЙ Дев'ятий Дев'ятий", "реабілітація бойове поранення", "Лікарня", start, end),
        row("ДЕСЯТИЙ Десятий Десятий", "поранення  бойове", "Лікарня", start, end),
        row("ОДИНАДЦЯТИЙ Одинадцятий Одинадцятий", "щось інше", "Лікарня", start, end),
    ]})
    non_combat = ADDON_NON_COMBAT_TREATMENT_STATUS
    assert records == [
        ("ПЕРШИЙ Перший Перший", "ЛМР", date(2026, 10, 1), date(2026, 10, 4), MEDICAL_SHEET, date(2026, 10, 4)),
        ("ДРУГИЙ Другий Другий", "БПШП", date(2026, 10, 2), date(2026, 10, 5), MEDICAL_SHEET, date(2026, 10, 5)),
        ("ТРЕТІЙ Третій Третій", "БПШП", date(2026, 10, 2), None, MEDICAL_SHEET, None),
        ("ЧЕТВЕРТИЙ Четвертий Четвертий", non_combat, date(2026, 10, 3), date(2026, 10, 6), MEDICAL_SHEET, date(2026, 10, 6)),
        ("П'ЯТИЙ П'ятий П'ятий", non_combat, date(2026, 10, 3), date(2026, 10, 7), MEDICAL_SHEET, date(2026, 10, 7)),
    ] + [
        (name, status, date(2026, 10, 1), date(2026, 10, 4), MEDICAL_SHEET, date(2026, 10, 4))
        for name, status in (
            ("ШОСТИЙ Шостий Шостий", "БПШП"), ("СЬОМИЙ Сьомий Сьомий", non_combat),
            ("ВОСЬМИЙ Восьмий Восьмий", non_combat), ("ДЕВ'ЯТИЙ Дев'ятий Дев'ятий", "БПШП"),
            ("ДЕСЯТИЙ Десятий Десятий", "БПШП"),
        )
    ]
    assert ADDON_ONE_OF_STATUSES[non_combat] == ("ШП", "ЛМР", "ВПСЗ")


def test_combat_wound_is_bpshp_even_in_the_own_unit_facility(tmp_path):
    """Рішення користувача, реальний випадок: "поранення бойове", заклад
    "В/ч А0000" (власна частина) - БПШП, а не ЛМР; інакше Табель з ЛМР на ці
    дні проходив звірку з ЦВС без розбіжності. Небойове чи соматика у власній
    частині - як і раніше ЛМР."""
    def row(name, kind):
        return [None, 1, "Підрозділ1", "матрос", name, kind, datetime(2026, 11, 8), "В/ч А0000", "№1", datetime(2026, 11, 13)]

    records = _records(tmp_path, {MEDICAL_SHEET: [
        row("ПЕРШИЙ Перший Перший", "поранення бойове"),
        row("ДРУГИЙ Другий Другий", "травмування бойове"),
        row("ТРЕТІЙ Третій Третій", "поранення"),
        row("ЧЕТВЕРТИЙ Четвертий Четвертий", "після полону"),
        row("П'ЯТИЙ П'ятий П'ятий", "поранення не бойове"),
        row("ШОСТИЙ Шостий Шостий", "соматика"),
        row("СЬОМИЙ Сьомий Сьомий", "щось інше"),
    ]})

    assert [(name, status) for name, status, *_rest in records] == [
        ("ПЕРШИЙ Перший Перший", "БПШП"), ("ДРУГИЙ Другий Другий", "БПШП"), ("ТРЕТІЙ Третій Третій", "БПШП"),
        ("ЧЕТВЕРТИЙ Четвертий Четвертий", "БПШП"), ("П'ЯТИЙ П'ятий П'ятий", "ЛМР"), ("ШОСТИЙ Шостий Шостий", "ЛМР"),
        ("СЬОМИЙ Сьомий Сьомий", "ЛМР"),
    ]


def test_missing_starts_on_the_disappearance_date_and_skips_szch(tmp_path):
    records = _records(tmp_path, {MISSING_SHEET: [
        [1, "Стрілець", "Підрозділ1", "матрос", "ПЕРШИЙ Перший Перший", datetime(2024, 4, 29), "безвісті", datetime(2026, 6, 14)],
        [2, "Стрілець", "Підрозділ1", "матрос", "ДРУГИЙ Другий Другий", datetime(2024, 4, 29), "СЗЧ", datetime(2026, 6, 14)],
    ]})
    assert records == [("ПЕРШИЙ Перший Перший", "БЗ", date(2026, 6, 14), None, MISSING_SHEET, None)]


def test_captivity_lasts_through_the_release_day(tmp_path):
    """Рішення користувача 23.12.2026 (реальний випадок): звільнення з полону
    15.12, шпиталь з 16.12 - по 15.12 включно людина в полоні."""
    records = _records(tmp_path, {CAPTIVITY_SHEET: [
        [1, "солдат", "ПЕРШИЙ Перший Перший", datetime(1990, 1, 1), datetime(2024, 8, 13), datetime(2026, 10, 5)],
        [2, "солдат", "ДРУГИЙ Другий Другий", datetime(1990, 1, 1), datetime(2024, 8, 4), None],
    ]})
    assert records == [
        ("ПЕРШИЙ Перший Перший", "полон", date(2024, 8, 13), date(2026, 10, 5), CAPTIVITY_SHEET, None),
        ("ДРУГИЙ Другий Другий", "полон", date(2024, 8, 4), None, CAPTIVITY_SHEET, None),
    ]


def test_killed_starts_from_the_death_certificate_date_and_skips_the_column_number_row(tmp_path):
    """Рішення користувача: "Загиб" - лише з лікарського
    свідоцтва про смерть (реальний випадок: дата втрат раніша, свідоцтво -
    від 08.10.2026, і саме з нього має бути "Загиб"). Свідоцтво порожнє чи
    без дати - запису немає (статус лишається БЗ): "Дата втрат (смерті)" не
    враховується зовсім. Період відкритий."""
    records = _records(tmp_path, {KILLED_SHEET: [
        [None, 1, "матрос", "ПЕРШИЙ Перший Перший", datetime(2026, 10, 2), "№1 від 08.10.2026"],
        [None, 2, "матрос", "ДРУГИЙ Другий Другий", "03.10.2026 (уточнено)", None],
        [None, 3, "матрос", "ТРЕТІЙ Третій Третій", datetime(2026, 10, 1), datetime(2026, 10, 5)],
        [None, 4, "матрос", "ЧЕТВЕРТИЙ Четвертий Четвертий", datetime(2026, 10, 1), "№2, 06.10.2026"],
        [None, 5, "матрос", "П'ЯТИЙ П'ятий П'ятий", datetime(2026, 10, 4), "№3"],
    ]})
    assert records == [
        ("ПЕРШИЙ Перший Перший", "Загиб", date(2026, 10, 8), None, KILLED_SHEET, None),
        ("ТРЕТІЙ Третій Третій", "Загиб", date(2026, 10, 5), None, KILLED_SHEET, None),
        ("ЧЕТВЕРТИЙ Четвертий Четвертий", "Загиб", date(2026, 10, 6), None, KILLED_SHEET, None),
    ]


def test_every_record_carries_the_source_file(tmp_path):
    wb = load_addon_workbook(write_cvs(tmp_path / "cvs.xlsx", {KILLED_SHEET: [
        [None, 1, "матрос", "ПЕРШИЙ Перший Перший", datetime(2026, 10, 2), "№1 від 08.10.2026"],
    ]}))
    assert [r["source_file"] for r in cr.read_all_period_records(wb, "Книга ЦВС")] == ["Книга ЦВС"]


def test_headers_are_found_regardless_of_case_spaces_and_apostrophe(tmp_path):
    wb = Workbook()
    ws = wb.worksheets[0]
    ws.append(["№", "  прізвище  ІМ’Я по батькові ", "Соматика / травмування / поранення", "дата надходження в мед заклад",
               "лікувальний заклад", "ДАТА ВИПИСКИ"])
    ws.append([1, "ПЕРШИЙ Перший Перший", "соматика", datetime(2026, 10, 1), "Лікарня", datetime(2026, 10, 2)])
    assert cr.is_cvs_workbook(wb)
    assert [r["status"] for r in cr.read_all_period_records(wb, "cvs")] == [ADDON_NON_COMBAT_TREATMENT_STATUS]


def test_is_cvs_workbook_rejects_book61_and_unrelated_books(tmp_path):
    assert not cr.is_cvs_workbook(load_addon_workbook(write_full_book61(tmp_path / "book61.xlsm", {})))
    wb = Workbook()
    wb.worksheets[0].append(["ПІБ", "Щось інше"])
    assert not cr.is_cvs_workbook(wb)
    assert cr.is_cvs_workbook(load_addon_workbook(write_cvs(tmp_path / "cvs.xlsx", {VLK_SHEET: []})))


def test_vlk_without_a_document_date_marks_its_one_day_end_as_assumed(tmp_path):
    """Один день без дати документа - лише припущення, а не відомий кінець
    ВЛК (рішення користувача: відкритий ВЛК book61 ним не
    обривається, content/addon_mismatch_checker.py::_ends_the_same_episode)."""
    wb = load_addon_workbook(write_cvs(tmp_path / "cvs.xlsx", {VLK_SHEET: [
        [1, "ПЕРШИЙ Перший Перший", "матрос", datetime(2026, 9, 1), datetime(2026, 10, 13), "Стаціонар", None],
        [2, "ДРУГИЙ Другий Другий", "матрос", datetime(2026, 9, 1), datetime(2026, 10, 13), "№1 від 13.10.2026", None],
        [3, "ТРЕТІЙ Третій Третій", "матрос", datetime(2026, 9, 1), datetime(2026, 10, 13), "№2 від 15.10.2026", None],
    ]}))

    records = cr.read_all_period_records(wb, "cvs")

    assert [(r["pib_raw"], r["end_date"], r["end_assumed"]) for r in records] == [
        ("ПЕРШИЙ Перший Перший", date(2026, 10, 13), True),
        ("ДРУГИЙ Другий Другий", date(2026, 10, 13), False),
        ("ТРЕТІЙ Третій Третій", date(2026, 10, 15), False),
    ]


def test_norm_and_date_tolerate_empty_and_impossible_values():
    assert cr._norm(None) == ""
    assert cr._date("від 31.02.2026") is None


def test_captivity_without_a_start_date_gives_no_record():
    assert cr._captivity_record(None, "ПЕРШИЙ Перший Перший", {"Дата в полоні": None}) is None


def test_vlk_conclusions_with_what_was_decided(tmp_path):
    """Висновок ВЛК - від "Дата проходження ВЛК" (немає - від дня висновку) до
    дати документа ("Довідка ... від 17.11.2026"), рішення - "Рішення влк",
    причина - ще й "Травма ...". "Стаціонар" - людину під час ВЛК поклали до
    шпиталю, а лише "Дата проходження" без рішення - ВЛК ще триває: не
    висновки."""
    wb = load_addon_workbook(write_cvs(tmp_path / "cvs.xlsx", {VLK_SHEET: [
        [1, "ПЕРШИЙ Перший Перший", "матрос", datetime(2026, 11, 10), datetime(2026, 11, 12),
         "Довідка військово-лікарської комісії №2026-1117 від 17.11.2026",
         "Потребує тривалого лікування протягом 120 діб", "№1", "тяжке по пораненню"],
        [2, "ПЕРШИЙ Перший Перший", "матрос", datetime(2026, 9, 3), datetime(2026, 9, 4), "Стаціонар",
         "Госпіталізований під час проходження ВЛК", "№2"],
        [3, "ДРУГИЙ Другий Другий", "матрос", None, None,
         "Свідоцтво про хворобу №2026-1001 від 01.10.2026 Протокол №5", "Не придатний", "№3", None, "соматичний"],
        [4, "ДРУГИЙ Другий Другий", "матрос", None, datetime(2026, 11, 20), None, None, "№4"],
    ]}))

    assert cr.read_vlk_conclusions(wb) == [
        {"pib_raw": "ПЕРШИЙ Перший Перший", "start_date": date(2026, 11, 12), "date": date(2026, 11, 17),
         "source_sheet": "ВЛК", "treatment_days": 120, "long_treatment": True, "wound": True,
         "text": "Потребує тривалого лікування протягом 120 діб"},
        {"pib_raw": "ДРУГИЙ Другий Другий", "start_date": date(2026, 10, 1), "date": date(2026, 10, 1),
         "source_sheet": "ВЛК", "treatment_days": None, "long_treatment": False, "wound": False, "text": "Не придатний"},
    ]
    assert cr.read_vlk_conclusions(load_addon_workbook(write_cvs(tmp_path / "empty.xlsx", {MEDICAL_SHEET: []}))) == []


@pytest.mark.parametrize("document, passed, expected", [
    ("Довідка №2026-021-0952 від12.02.2026", None, date(2026, 2, 12)),
    ("№2025-1230-1149-0986-7 віл 30.12.2025", None, date(2025, 12, 30)),
    # Помилка в році, дати немає - день із номера довідки.
    ("Довідка №2026-1028-1527-5158-3 від 28.10.206", datetime(2026, 10, 30), date(2026, 10, 28)),
    ("Довідка №2026-0530-1002-1822-3", None, date(2026, 5, 30)),
    ("Довідка №2026-1332-1002-1822-3", datetime(2026, 10, 30), date(2026, 10, 30)),  # такого дня немає
    (None, datetime(2026, 10, 30), date(2026, 10, 30)),
    ("Довідка №3789", None, None),
])
def test_vlk_conclusion_date_is_found_despite_typos(tmp_path, document, passed, expected):
    """Реальні рядки ЦВС: висновок зі строком лікування не має губитися через
    описку в даті документа - виплату тоді зупинило б."""
    wb = load_addon_workbook(write_cvs(tmp_path / "cvs.xlsx", {VLK_SHEET: [
        [1, "ПЕРШИЙ Перший Перший", "матрос", None, passed, document, "Потребує тривалого лікування протягом 30 діб"],
    ]}))

    assert [item["date"] for item in cr.read_vlk_conclusions(wb)] == ([expected] if expected else [])
