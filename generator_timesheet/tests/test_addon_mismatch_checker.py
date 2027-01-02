import os
import unicodedata
from collections import Counter
from datetime import date, datetime

import pytest
from book61_fixtures import ALL_SHEET_HEADERS, write_book61, write_full_book61
from cvs_fixtures import MEDICAL_SHEET, VLK_SHEET, write_cvs
from openpyxl import Workbook, load_workbook
from ppp_fixtures import write_ppp_book
from treatment_fixtures import write_treatment_journal

from constants import (
    ADDON_BOOK_KINDS,
    ADDON_NON_COMBAT_TREATMENT_STATUS,
    ADDON_PPP_KIND,
    ADDON_TREATMENT_JOURNAL_KIND,
    ADDON_TREATMENT_JOURNAL_STATUS,
    PAYMENT_NOT_PAID_STATUS,
)
import content.addon_mismatch_checker as amc
from content import ppp_reader
from content.ignore_marks import DAYS, IGNORE_TABLE, Mark, read_marks
from content.oblik_timesheet import Timesheet, normalize_name
from content.report_pib_column import pib_column_width
from content.unit_check_sheet import MESSAGE_TITLE
import generators.check_addon_mismatches as cam
from generators.check_addon_mismatches import addon_files, check_addon_mismatches_file, cross_check_addons

_HEADER = ["ПОСАДА", "ЗВАННЯ", "ПІБ", datetime(2026, 7, 1), datetime(2026, 7, 2), datetime(2026, 7, 3)]
_WEEK_HEADER = ["ПОСАДА", "ЗВАННЯ", "ПІБ"] + [datetime(2026, 10, day) for day in range(1, 8)]


def _write_roster(path, rows, header=_HEADER):
    wb = Workbook()
    ws = wb.worksheets[0]
    ws.title = "Табель"
    for col_idx, value in enumerate(header, start=1):
        ws.cell(row=1, column=col_idx, value=value)
    for row_idx, row_values in enumerate(rows, start=2):
        for col_idx, value in enumerate(row_values, start=1):
            ws.cell(row=row_idx, column=col_idx, value=value)
    wb.save(str(path))
    return str(path)


def _period(pib_raw, status, start, end, source_sheet="ВП", source_file="book61"):
    return {
        "pib_raw": pib_raw, "status": status, "start_date": start, "end_date": end,
        "source_sheet": source_sheet, "source_file": source_file,
    }


# --- _statuses_match ---------------------------------------------------------

def test_statuses_match_exact():
    assert amc._statuses_match("ВП", "ВП") is True
    assert amc._statuses_match("ВП", "ВЛК") is False


def test_statuses_match_treats_bpshp_and_vpbp_as_equivalent():
    """Рішення користувача: book61 НЕ розрізняє "БПШП"/"ВПБП"
    на рівні даних (content/addon_reader.py::read_shp_family_periods)."""
    assert amc._statuses_match("БПШП", "ВПБП") is True
    assert amc._statuses_match("ВПБП", "БПШП") is True


def test_statuses_match_treats_ppd_and_nov_as_equivalent():
    """Рішення користувача: "ППД" і "НОВ" ідентичні статуси,
    це не розбіжність (незалежно від регістру написання в Табелі)."""
    assert amc._statuses_match("ППД", "НОВ") is True
    assert amc._statuses_match("НОВ", "ППД") is True
    assert amc._statuses_match("ППД", "Нов") is True
    assert amc._statuses_match("СЗЧ", "НОВ") is False


def test_statuses_match_treats_zagyb_and_smert_as_equivalent():
    """Рішення користувача: "Смерть" і "Загиб" не дають
    розбіжності між собою (реальний випадок: book61 "Загиб", Табель
    "Смерть")."""
    assert amc._statuses_match("Загиб", "Смерть") is True
    assert amc._statuses_match("Смерть", "Загиб") is True
    assert amc._statuses_match("Загиб", "РВЗ") is False


def test_statuses_match_treats_zvil_and_zvilnenyi_as_equivalent():
    """Рішення користувача: "Звіль" (book61, Алф2) і "ЗВІЛЬНЕНИЙ" (Табель) -
    один статус, у mis_match.xlsx не розбіжність."""
    assert amc._statuses_match("Звіль", "ЗВІЛЬНЕНИЙ") is True
    assert amc._statuses_match("ЗВІЛЬНЕНИЙ", "Звіль") is True
    assert amc._statuses_match("Звіль.", "ЗВІЛЬНЕНИЙ") is True
    assert amc._statuses_match("Звіль", "РВЗ") is False


def test_statuses_match_treats_ppd_and_bzvp_as_equivalent():
    """Рішення користувача: "ППД" і "БЗВП" ідентичні статуси,
    це не розбіжність."""
    assert amc._statuses_match("ППД", "БЗВП") is True
    assert amc._statuses_match("БЗВП", "ППД") is True
    assert amc._statuses_match("ППД", "Бзвп") is True


def test_statuses_match_prefers_tabel_10_med_over_book61_vpsz():
    """Рішення користувача: book61 "ВПСЗ", Табель "10_МЕД":
    пріоритетніший 10_МЕД (за нього платиться), це не розбіжність. Пріоритет
    односторонній - це не еквівалентність статусів."""
    assert amc._statuses_match("ВПСЗ", "10_МЕД") is True
    assert amc._statuses_match("ВПСЗ", "10_мед") is True
    assert amc._statuses_match("10_МЕД", "ВПСЗ") is False
    assert amc._statuses_match("ВПСЗ", "РВЗ") is False


@pytest.mark.parametrize("expected", ["БЗВП", "Адап"])
def test_statuses_match_prefers_tabel_rrez_over_an_expected_bzvp_or_adaptation(expected):
    """Рішення користувача: "РРез" пріоритетніший за "БЗВП" і
    "Адап": журнал очікує БЗВП/Адап, Табель - РРез (будь-яке написання) - не
    розбіжність; навпаки (очікується РРез, у Табелі БЗВП/Адап) - розбіжність."""
    assert amc._statuses_match(expected, "РРез") is True
    assert amc._statuses_match(expected, "Ррез") is True
    assert amc._statuses_match("РРез", expected) is False


def test_find_period_mismatches_skips_vpsz_when_tabel_has_10_med(tmp_path):
    path = _write_roster(tmp_path / "ОБЛІК.xlsx", [
        ["Посада1", "сержант", "ПЕРШИЙ Перший Перший", "10_МЕД", "10_МЕД", "10_МЕД"],
    ])
    timesheet = Timesheet(path, "Табель")
    records = [_period("ПЕРШИЙ Перший Перший", "ВПСЗ", date(2026, 7, 1), None, source_sheet="ВП")]

    assert amc.find_period_mismatches(timesheet, records) == []


def test_find_period_mismatches_skips_a_person_whose_only_difference_is_ppd_vs_nov(tmp_path):
    path = _write_roster(tmp_path / "ОБЛІК.xlsx", [
        ["Посада1", "сержант", "ПЕРШИЙ Перший Перший", "НОВ", "НОВ", "ППД"],
    ])
    timesheet = Timesheet(path, "Табель")
    records = [_period("ПЕРШИЙ Перший Перший", "ППД", date(2026, 7, 1), None, source_sheet="ППД")]

    assert amc.find_period_mismatches(timesheet, records) == []


def test_write_addon_mismatch_report_shows_the_tabel_value_for_an_equivalent_status(tmp_path):
    """Рішення користувача: пріоритет Табеля: для ППД/НОВ
    клітинка - ОДНА (об'єднана), без заливки, зі значенням із Табеля."""
    period_mismatches = [{
        "source_file": "book61",
        "sources": ["book61: ППД", "book61: СЗЧ"], "roster_pidrozdil": "Підрозділ1",
        "roster_pib_raw": "ПЕРШИЙ Перший Перший", "addon_pib_raw": "ПЕРШИЙ Перший Перший",
        "dates": {date(2026, 10, 1): ("НОВ", "ППД"), date(2026, 10, 2): ("РВЗ", "СЗЧ")},
    }]
    output_path = str(tmp_path / "mis_match.xlsx")

    amc.write_addon_mismatch_report(period_mismatches, [], output_path)

    ws = load_workbook(output_path)["book61"]
    assert ws.cell(row=2, column=5).value == "НОВ"  # перед датами - "Ігнорувати"
    assert "E2:E3" in {str(merged) for merged in ws.merged_cells.ranges}
    assert ws.cell(row=2, column=5).fill.start_color.rgb == amc.MATCH_FILL.start_color.rgb


def test_statuses_match_treats_none_as_distinct_from_any_status():
    assert amc._statuses_match("ВП", None) is False


def test_statuses_match_treats_payment_converted_forms_as_equivalent():
    """Реальні випадки на output/ОБЛІК.xlsx: apply_payment_values (content/
    oblik_timesheet.py) може замінити ПОДІЄВИЙ статус на фіксовану
    категорію виплати (constants.py: PAYMENT_STATUS_CONVERSIONS/
    PAYMENT_STATUS_OVERRIDES) - book61 звіряється зі своїм ВЛАСНИМ,
    незалежним визначенням факту (до будь-якої конвертації), тож це й
    далі ТА САМА ситуація, а не розбіжність ("БПШП"/"100_БПШП",
    "ВД"/10)."""
    assert amc._statuses_match("БПШП", "100_БПШП") is True
    assert amc._statuses_match("ВД", 10) is True
    assert amc._statuses_match("ВПСЗ", "100_ВПБП") is True


def test_statuses_match_does_not_treat_navch_as_equivalent_to_10():
    """Застереження користувача: "10" еквівалентний "ВД", АЛЕ якщо book61
    очікує саме "Навч" (не "ВД") - число 10 в Табелі й далі МАЄ лишатись
    розбіжністю, а не гаситись через ширше правило "10 ~ ВД" вище."""
    assert amc._statuses_match("Навч", 10) is False


# --- find_period_mismatches ---------------------------------------------------

def test_find_period_mismatches_skips_a_matching_period(tmp_path):
    path = _write_roster(tmp_path / "ОБЛІК.xlsx", [
        ["Посада1", "сержант", "ПЕРШИЙ Перший Перший", "ВП", "ВП", "РВЗ"],
    ])
    timesheet = Timesheet(path, "Табель")
    records = [_period("ПЕРШИЙ Перший Перший", "ВП", date(2026, 7, 1), date(2026, 7, 2))]

    assert amc.find_period_mismatches(timesheet, records) == []


def test_find_period_mismatches_reports_a_genuine_mismatch(tmp_path):
    path = _write_roster(tmp_path / "ОБЛІК.xlsx", [
        ["Посада1", "сержант", "ПЕРШИЙ Перший Перший", "РВЗ", "РВЗ", "РВЗ"],
    ])
    timesheet = Timesheet(path, "Табель")
    records = [_period("ПЕРШИЙ Перший Перший", "ВП", date(2026, 7, 1), date(2026, 7, 2))]

    results = amc.find_period_mismatches(timesheet, records)

    assert len(results) == 1
    assert results[0]["sources"] == ["book61: ВП"]
    assert results[0]["roster_pib_raw"] == "ПЕРШИЙ Перший Перший"
    assert results[0]["dates"] == {
        date(2026, 7, 1): ("РВЗ", "ВП"),
        date(2026, 7, 2): ("РВЗ", "ВП"),
    }


def test_find_period_mismatches_ignores_not_yet_filled_in_cells(tmp_path):
    """Реальний випадок (виявлено на book61.xlsm): дата ПІСЛЯ останнього
    наявного рапорту - apply_events (content/oblik_timesheet.py) навмисно
    лишає такі колонки порожніми - це НЕ розбіжність, ще просто немає
    даних, щоб судити."""
    path = _write_roster(tmp_path / "ОБЛІК.xlsx", [
        ["Посада1", "сержант", "ПЕРШИЙ Перший Перший", "ВП", None, None],
    ])
    timesheet = Timesheet(path, "Табель")
    records = [_period("ПЕРШИЙ Перший Перший", "ВП", date(2026, 7, 1), date(2026, 7, 3))]

    assert amc.find_period_mismatches(timesheet, records) == []


def test_find_period_mismatches_never_includes_a_person_missing_from_the_roster(tmp_path):
    """Рішення користувача: БЕЗ винятків: кого немає в Табелі,
    той не звіряється з жодним аркушем book61 (реальні випадки з аркушів
    "ВД" і "СЗЧ" хибно потрапляли в mis_match.xlsx)."""
    path = _write_roster(tmp_path / "ОБЛІК.xlsx", [
        ["Посада1", "сержант", "ІНШИЙ Інший Інший", "РВЗ", "РВЗ", "РВЗ"],
    ])
    timesheet = Timesheet(path, "Табель")
    records = [
        _period("ПЕРШИЙ Перший Перший", "Навч", date(2026, 7, 1), date(2026, 7, 2), source_sheet="ВД"),
        _period("ДРУГИЙ Другий Другий", "ППД", date(2026, 7, 1), None, source_sheet="ППД"),
        _period("ТРЕТІЙ Третій Третій", "СЗЧ", date(2026, 7, 1), None, source_sheet="СЗЧ"),
        _period("ЧЕТВЕРТИЙ Четвертий Четвертий", "ПРВДБ", date(2023, 10, 31), None, source_sheet="Алф2"),
    ]

    assert amc.find_period_mismatches(timesheet, records) == []


def test_find_period_mismatches_builds_one_sequential_timeline_per_person(tmp_path):
    """Рішення користувача (реальний випадок): book61 "ППД" до
    04.10, "ШП" 03.10-06.10, "СЗЧ" з 06.10 - ОДИН рядок звіту, кожен період
    триває до дня перед початком наступного: ППД до 02.10 -> ШП
    03.10-05.10 -> СЗЧ з 06.10."""
    path = _write_roster(tmp_path / "ОБЛІК.xlsx", [
        ["Посада1", "сержант", "ПЕРШИЙ Перший Перший", "ППД", "ППД", "ШП", "ШП", "ШП", "СЗЧ", "РВЗ"],
    ], header=_WEEK_HEADER)
    timesheet = Timesheet(path, "Табель")
    records = [
        _period("ПЕРШИЙ Перший Перший", "СЗЧ", date(2026, 10, 6), None, source_sheet="СЗЧ"),
        _period("ПЕРШИЙ Перший Перший", "ППД", date(2026, 8, 13), date(2026, 10, 4), source_sheet="ППД"),
        _period("ПЕРШИЙ Перший Перший", "ШП", date(2026, 10, 3), date(2026, 10, 6), source_sheet="ШП"),
    ]

    results = amc.find_period_mismatches(timesheet, records)

    assert len(results) == 1
    assert results[0]["sources"] == ["book61: ППД", "book61: ШП", "book61: СЗЧ"]
    assert {d.day: expected for d, (_actual, expected) in results[0]["dates"].items()} == {
        1: "ППД", 2: "ППД", 3: "ШП", 4: "ШП", 5: "ШП", 6: "СЗЧ", 7: "СЗЧ",
    }


def test_find_period_mismatches_does_not_revive_an_old_open_status_after_newer_periods(tmp_path):
    """Реальний випадок, підтверджений користувачем: "Звіль" з Алф2 за
    2025 рік (відкритий) не може діяти в 2026, якщо після нього вже є
    пізніші періоди (ВЛК, що закінчився 03.10) - новіша подія закриває
    давню, і після кінця ВЛК "Звіль" НЕ повертається."""
    path = _write_roster(tmp_path / "ОБЛІК.xlsx", [
        ["Посада1", "сержант", "ПЕРШИЙ Перший Перший", "ВЛК", "ВЛК", "ВЛК", "РВЗ", "РВЗ", "РВЗ", "РВЗ"],
    ], header=_WEEK_HEADER)
    timesheet = Timesheet(path, "Табель")
    records = [
        _period("ПЕРШИЙ Перший Перший", "Звіль", date(2025, 11, 15), None, source_sheet="Алф2"),
        _period("ПЕРШИЙ Перший Перший", "ВЛК", date(2026, 9, 28), date(2026, 10, 3), source_sheet="ВЛК"),
    ]

    assert amc.find_period_mismatches(timesheet, records) == []


def test_find_period_mismatches_does_not_revive_an_open_szch_after_a_later_period(tmp_path):
    """Реальний випадок, підтверджений користувачем: СЗЧ з лютого (без дати
    повернення в book61) "повертався" після ВП, що закінчився 03.10, - і
    04.10 хибно очікувалось СЗЧ. Пізніша подія закриває СЗЧ назавжди."""
    path = _write_roster(tmp_path / "ОБЛІК.xlsx", [
        ["Посада1", "сержант", "ПЕРШИЙ Перший Перший", "ВП", "ВП", "ВП", "РВЗ", "РВЗ", "РВЗ", "РВЗ"],
    ], header=_WEEK_HEADER)
    timesheet = Timesheet(path, "Табель")
    records = [
        _period("ПЕРШИЙ Перший Перший", "СЗЧ", date(2026, 2, 28), None, source_sheet="СЗЧ"),
        _period("ПЕРШИЙ Перший Перший", "ВП", date(2026, 9, 17), date(2026, 10, 3), source_sheet="ВП"),
    ]

    assert amc.find_period_mismatches(timesheet, records) == []


def test_find_period_mismatches_ends_a_final_status_at_the_next_event_even_if_it_is_later_resumable(tmp_path):
    """"Розп"/"Звіль"/... - остаточні статуси: пізніший ВП закриває їх
    назавжди, навіть коли сам ВП короткий і після нього нічого немає."""
    path = _write_roster(tmp_path / "ОБЛІК.xlsx", [
        ["Посада1", "сержант", "ПЕРШИЙ Перший Перший", "Розп", "ВП", "ВП", "РВЗ", "РВЗ", "РВЗ", "РВЗ"],
    ], header=_WEEK_HEADER)
    timesheet = Timesheet(path, "Табель")
    records = [
        _period("ПЕРШИЙ Перший Перший", "Розп", date(2026, 9, 1), None, source_sheet="Алф2 (Розп)"),
        _period("ПЕРШИЙ Перший Перший", "ВП", date(2026, 10, 2), date(2026, 10, 3), source_sheet="ВП"),
    ]

    assert amc.find_period_mismatches(timesheet, records) == []


def test_find_period_mismatches_ends_an_open_period_at_the_next_event_except_ppd(tmp_path):
    """Реальний випадок (книга ЦВС): лікування без "Дата виписки" не
    "повертається" після пізнішої ВЛК до кінця місяця; відкритий ППД -
    повертається (людина знову на ППД після лікування)."""
    path = _write_roster(tmp_path / "ОБЛІК.xlsx", [
        ["Посада1", "сержант", "ПЕРШИЙ Перший Перший", "ШП", "ВЛК", "100", "100", "100", "100", "100"],
        ["Посада2", "матрос", "ДРУГИЙ Другий Другий", "ППД", "ШП", "ППД", "ППД", "ППД", "ППД", "ППД"],
    ], header=_WEEK_HEADER)
    timesheet = Timesheet(path, "Табель")
    records = [
        _period("ПЕРШИЙ Перший Перший", "ШП", date(2026, 9, 20), None, source_sheet="СОМАТИКА-ПОРАНЕНІ"),
        _period("ПЕРШИЙ Перший Перший", "ВЛК", date(2026, 10, 2), date(2026, 10, 2), source_sheet="ВЛК"),
        _period("ДРУГИЙ Другий Другий", "ППД", date(2026, 9, 1), None, source_sheet="ППД"),
        _period("ДРУГИЙ Другий Другий", "ШП", date(2026, 10, 2), date(2026, 10, 2), source_sheet="ШП"),
    ]

    assert amc.find_period_mismatches(timesheet, records) == []


def test_find_period_mismatches_ends_an_open_period_where_another_book_ends_the_same_status(tmp_path):
    """Реальний випадок, підтверджений користувачем: book61 "ВЛК" з 14.10
    без "Кінець (ВЛК)", ЦВС - ВЛК 14.10-20.10 (той самий день початку) -
    з 21.10 ВЛК не очікується. Так само, коли запис іншої книги почався
    раніше, але закінчився вже після початку відкритого періоду."""
    path = _write_roster(tmp_path / "ОБЛІК.xlsx", [
        ["Посада1", "сержант", "ПЕРШИЙ Перший Перший", "РВЗ", "ВЛК", "ВЛК", "ВЛК", "100", "100", "100"],
        ["Посада2", "матрос", "ДРУГИЙ Другий Другий", "ШП", "ШП", "ШП", "ШП", "100", "100", "100"],
    ], header=_WEEK_HEADER)
    timesheet = Timesheet(path, "Табель")
    records = [
        _period("ПЕРШИЙ Перший Перший", "ВЛК", date(2026, 10, 2), None, source_sheet="ВЛК"),
        _period("ПЕРШИЙ Перший Перший", "ВЛК", date(2026, 10, 2), date(2026, 10, 4), source_sheet="ВЛК", source_file="cvs"),
        _period("ДРУГИЙ Другий Другий", "ШП", date(2026, 10, 2), None, source_sheet="ШП"),
        _period("ДРУГИЙ Другий Другий", "ШП", date(2026, 10, 1), date(2026, 10, 4), source_sheet="СОМАТИКА-ПОРАНЕНІ",
                source_file="cvs"),
    ]

    assert amc.find_period_mismatches(timesheet, records) == []


def test_find_period_mismatches_resumes_a_regular_period_after_an_interruption(tmp_path):
    """Звичайний (не остаточний) період, перерваний коротшим пізнішим, -
    продовжується після нього до власного кінця за book61."""
    path = _write_roster(tmp_path / "ОБЛІК.xlsx", [
        ["Посада1", "сержант", "ПЕРШИЙ Перший Перший", "ВП", "ВП", "ВЛК", "ВЛК", "ВП", "РВЗ", "РВЗ"],
    ], header=_WEEK_HEADER)
    timesheet = Timesheet(path, "Табель")
    records = [
        _period("ПЕРШИЙ Перший Перший", "ВП", date(2026, 10, 1), date(2026, 10, 6), source_sheet="ВП"),
        _period("ПЕРШИЙ Перший Перший", "ВЛК", date(2026, 10, 3), date(2026, 10, 4), source_sheet="ВЛК"),
    ]

    results = amc.find_period_mismatches(timesheet, records)

    assert len(results) == 1
    assert {d.day: expected for d, (_actual, expected) in results[0]["dates"].items()} == {
        1: "ВП", 2: "ВП", 3: "ВЛК", 4: "ВЛК", 5: "ВП", 6: "ВП",
    }


def test_find_period_mismatches_accepts_the_whole_arrival_sequence_without_errors(tmp_path):
    """Рішення користувача ("Прибулі у ВД"): до зарахування в
    списки - "РРез", від зарахування - лише "ППД" (у Табелі - 10), у день
    прийому посади - будь-який статус (навіть коли паралельний аркуш "ППД"
    каже інакше), далі - знову аркуш "ППД". Жодної розбіжності."""
    path = _write_roster(tmp_path / "ОБЛІК.xlsx", [
        ["Посада1", "сержант", "ПЕРШИЙ Перший Перший", "Ррез", "Ррез", "Ррез", 10, 10, 30, 10],
    ], header=_WEEK_HEADER)
    timesheet = Timesheet(path, "Табель")
    records = [
        _period("ПЕРШИЙ Перший Перший", "ППД", date(2026, 9, 22), None, source_sheet="ППД"),
        _period("ПЕРШИЙ Перший Перший", "РРез", date(2026, 9, 22), date(2026, 10, 3), source_sheet="Прибулі у ВД"),
        _period("ПЕРШИЙ Перший Перший", "ППД", date(2026, 10, 4), date(2026, 10, 5), source_sheet="Прибулі у ВД"),
        _period("ПЕРШИЙ Перший Перший", amc.ANY_STATUS, date(2026, 10, 6), date(2026, 10, 6),
                source_sheet="Прибулі у ВД"),
    ]

    assert amc.find_period_mismatches(timesheet, records) == []


def test_find_period_mismatches_prefers_rvz_on_the_arrival_day(tmp_path):
    """Рішення користувача: у день прибуття з ШП/ВЛК/ВД
    пріоритетніший "РВЗ" (у Табелі для виплат - 30, 100): це НЕ
    розбіжність; сам статус аркуша в цей день - теж ні."""
    path = _write_roster(tmp_path / "ОБЛІК.xlsx", [
        ["Посада1", "сержант", "ПЕРШИЙ Перший Перший", "ШП", "ШП", 30, "РВЗ", "РВЗ", "РВЗ", "РВЗ"],
        ["Посада2", "матрос", "ДРУГИЙ Другий Другий", "ВЛК", "ВЛК", "Рвз", "РВЗ", "РВЗ", "РВЗ", "РВЗ"],
        ["Посада3", "матрос", "ТРЕТІЙ Третій Третій", "ВД", 100, "РВЗ", "РВЗ", "РВЗ", "РВЗ", "РВЗ"],
        ["Посада4", "матрос", "ЧЕТВЕРТИЙ Четвертий Четвертий", "ШП", "ШП", "ШП", "РВЗ", "РВЗ", "РВЗ", "РВЗ"],
    ], header=_WEEK_HEADER)
    timesheet = Timesheet(path, "Табель")
    records = [
        {**_period("ПЕРШИЙ Перший Перший", "ШП", date(2026, 9, 28), date(2026, 10, 3), source_sheet="ШП"),
         "arrival_date": date(2026, 10, 3)},
        {**_period("ДРУГИЙ Другий Другий", "ВЛК", date(2026, 9, 28), date(2026, 10, 3), source_sheet="ВЛК"),
         "arrival_date": date(2026, 10, 3)},
        {**_period("ТРЕТІЙ Третій Третій", "ВД", date(2026, 9, 28), date(2026, 10, 2), source_sheet="ВД"),
         "arrival_date": date(2026, 10, 2)},
        {**_period("ЧЕТВЕРТИЙ Четвертий Четвертий", "ШП", date(2026, 9, 28), date(2026, 10, 3), source_sheet="ШП"),
         "arrival_date": date(2026, 10, 3)},
    ]

    assert amc.find_period_mismatches(timesheet, records) == []


def test_find_period_mismatches_still_flags_another_status_on_the_arrival_day(tmp_path):
    """Не "РВЗ"/30/100 і не сам статус аркуша (напр. СЗЧ) у день прибуття -
    і далі розбіжність; так само "РВЗ" ДО дня прибуття."""
    path = _write_roster(tmp_path / "ОБЛІК.xlsx", [
        ["Посада1", "сержант", "ПЕРШИЙ Перший Перший", "ШП", 30, "СЗЧ", "РВЗ", "РВЗ", "РВЗ", "РВЗ"],
    ], header=_WEEK_HEADER)
    timesheet = Timesheet(path, "Табель")
    records = [{**_period("ПЕРШИЙ Перший Перший", "ШП", date(2026, 9, 28), date(2026, 10, 3), source_sheet="ШП"),
                "arrival_date": date(2026, 10, 3)}]

    results = amc.find_period_mismatches(timesheet, records)

    assert len(results) == 1
    flagged = {d.day for d, (actual, expected) in results[0]["dates"].items() if not amc._statuses_match(expected, actual)}
    assert flagged == {2, 3}


def _flagged_days(results):
    return {d.day for result in results for d, (actual, expected) in result["dates"].items()
            if not amc._statuses_match(expected, actual)}


def _arrival(status, source_sheet, end=date(2026, 10, 3)):
    """ПЕРШИЙ: status з 01.10 до дня прибуття end (аркуш з ADDON_ARRIVAL_DAY_SHEETS)."""
    return {**_period("ПЕРШИЙ Перший Перший", status, date(2026, 10, 1), end, source_sheet=source_sheet),
            "arrival_date": end}


def _first_week(tmp_path, *days):
    """Табель ПЕРШОГО на 01-07.10: days, далі РВЗ."""
    cells = [*days, *["РВЗ"] * (7 - len(days))]
    return Timesheet(_write_roster(tmp_path / "ОБЛІК.xlsx", [["Посада1", "матрос", "ПЕРШИЙ Перший Перший", *cells]],
                                   header=_WEEK_HEADER), "Табель")


@pytest.mark.parametrize("source_sheet, status, arrived", [
    ("ВД", "Навч", "НОВ"),
    ("БЗВП", "БЗВП", "Адап"),
    ("БЗВП", "Навч", "Адап."),
    ("ШП", "ШП", "НОВ"),
], ids=["vd-training-then-nov", "own-unit-bzvp-then-adap", "training-centre-then-adap-dot", "treatment-then-nov"])
def test_newcomer_status_on_the_arrival_day_is_not_a_mismatch(tmp_path, source_sheet, status, arrived):
    """Реальні випадки: book61 ВД "навчання" з "Дата прибуття" 25.11 - у
    Табелі 25.11 "НОВ"; журнал обліку БП - БЗВП до 25.11, у Табелі 25.11
    "Адап". Того дня людина вже прибула, тож це не розбіжність, як і "РВЗ"."""
    timesheet = _first_week(tmp_path, status, status, arrived)

    assert amc.find_period_mismatches(timesheet, [_arrival(status, source_sheet)]) == []


def test_newcomer_paid_as_10_on_the_arrival_day_is_not_a_mismatch(tmp_path):
    """ОБЛІК для виплат: "НОВ" записаний як 10 - звіряється статус за числом."""
    timesheet = _first_week(tmp_path, "Навч", "Навч", 10)
    row_idx = timesheet.person_rows()[normalize_name("ПЕРШИЙ Перший Перший")]
    timesheet.statuses_behind_numbers[(row_idx, date(2026, 10, 3))] = "НОВ"

    assert amc.find_period_mismatches(timesheet, [_arrival("Навч", "ВД")]) == []


def test_10_on_the_arrival_day_without_a_newcomer_status_behind_it_is_still_a_mismatch(tmp_path):
    """10 без статусу за ним (немає рапортів) нічого не каже про прибуття."""
    timesheet = _first_week(tmp_path, "Навч", "Навч", 10)

    assert _flagged_days(amc.find_period_mismatches(timesheet, [_arrival("Навч", "ВД")])) == {3}


@pytest.mark.parametrize("record, flagged", [
    (_arrival("Навч", "ВД"), {2}),
    ({**_arrival("Навч", "ВД"), "arrival_date": None}, {2, 3}),
    (_arrival("ВП", "ВП"), {2, 3}),
], ids=["before-the-arrival-day", "end-is-not-an-arrival-day", "sheet-without-an-arrival-day"])
def test_newcomer_status_outside_the_arrival_day_is_still_a_mismatch(tmp_path, record, flagged):
    """"НОВ" - лише в сам день прибуття з ADDON_ARRIVAL_DAY_SHEETS (тут
    03.10): на день раніше, на кінці без прибуття ("у ... з ...") чи на аркуші
    без дня прибуття (ВП) - розбіжність."""
    timesheet = _first_week(tmp_path, record["status"], "НОВ", "НОВ")

    assert _flagged_days(amc.find_period_mismatches(timesheet, [record])) == flagged


_WITH_BOOK61 = {"book61": "book61"}


def _leave(end, planned_return=None):
    """ПЕРШИЙ: ВП з 01.10 до end; planned_return - лише "Дата 08 ранку"."""
    record = {**_period("ПЕРШИЙ Перший Перший", "ВП", date(2026, 10, 1), end, source_sheet="ВП"), "arrival_date": None}
    if planned_return is not None:
        record["planned_return"] = planned_return
    return record


def test_leave_on_the_planned_return_day_is_not_a_mismatch(tmp_path):
    """Реальний випадок: ВП з 10.11, "Дата 08 ранку" 27.11, "Дата прибуття"
    порожня, а файл БЧС підрозділу вже має на 27.11 "ВП" - людина могла ще
    не прибути. "РВЗ" того дня - теж не розбіжність."""
    records = [_leave(date(2026, 10, 3), planned_return=date(2026, 10, 4))]

    assert amc.find_period_mismatches(_first_week(tmp_path, "ВП", "ВП", "ВП", "ВП"), records,
                                      files_by_kind=_WITH_BOOK61) == []
    assert amc.find_period_mismatches(_first_week(tmp_path, "ВП", "ВП", "ВП", "РВЗ"), records,
                                      files_by_kind=_WITH_BOOK61) == []


def test_leave_after_the_planned_return_day_is_still_a_mismatch(tmp_path):
    results = amc.find_period_mismatches(
        _first_week(tmp_path, "ВП", "ВП", "ВП", "ВП", "ВП"), [_leave(date(2026, 10, 3), planned_return=date(2026, 10, 4))],
        files_by_kind=_WITH_BOOK61,
    )

    assert _flagged_days(results) == {5}
    assert results[0]["dates"][date(2026, 10, 5)] == ("ВП", "немає запису на аркуші ВП")


def test_leave_on_the_day_of_a_recorded_return_is_still_a_mismatch(tmp_path):
    """Із записаною "Дата прибуття" повернення - факт: "ВП" того дня -
    розбіжність, як і раніше."""
    results = amc.find_period_mismatches(
        _first_week(tmp_path, "ВП", "ВП", "ВП", "ВП"), [_leave(date(2026, 10, 3))], files_by_kind=_WITH_BOOK61,
    )

    assert _flagged_days(results) == {4}


def test_leave_on_the_planned_return_day_is_accepted_over_a_resumed_period(tmp_path):
    """Того дня шкала вже повертає попередній відкритий ППД, але "ВП" у
    Табелі однаково не розбіжність: людина могла ще не прибути."""
    records = [_period("ПЕРШИЙ Перший Перший", "ППД", date(2026, 9, 20), None, source_sheet="ППД"),
               _leave(date(2026, 10, 3), planned_return=date(2026, 10, 4))]

    results = amc.find_period_mismatches(
        _first_week(tmp_path, "ВП", "ВП", "ВП", "ВП", "ППД", "ППД", "ППД"), records, files_by_kind=_WITH_BOOK61,
    )

    assert _flagged_days(results) == set()


def test_check_accepts_both_returns_from_the_real_books(tmp_path):
    """Наскрізно з book61: ВП без "Дата прибуття" ("Дата 08 ранку" 04.10) і
    "ВП" у Табелі 04.10; ВД "навчання" з "Дата прибуття" 03.10 і "НОВ" у
    Табелі 03.10 - mis_match.xlsx не потрібен."""
    book61 = write_full_book61(tmp_path / "book61.xlsm", {
        "ВП": [[1, "Підрозділ1", "матрос", "ПЕРШИЙ Перший Перший", "від", date(2026, 10, 1), date(2026, 10, 4), None,
                "Друга частина щорічної відпустки"]],
        "ВД": [[1, "Підрозділ1", "матрос", "ДРУГИЙ Другий Другий", "вдр", date(2026, 9, 20), None, date(2026, 10, 3),
                "навчання", date(2026, 10, 5)]],
    })
    oblik = _write_roster(tmp_path / "ОБЛІК.xlsx", [
        ["Посада1", "матрос", "ПЕРШИЙ Перший Перший", "ВП", "ВП", "ВП", "ВП", "РВЗ", "РВЗ", "РВЗ"],
        ["Посада2", "матрос", "ДРУГИЙ Другий Другий", "Навч", "Навч", "НОВ", "РВЗ", "РВЗ", "РВЗ", "РВЗ"],
    ], header=_WEEK_HEADER)

    result = check_addon_mismatches_file(oblik, [book61], report_file_name=str(tmp_path / "mis_match.xlsx"),
                                         ignore_list=())

    assert result.period_mismatches == [] and result.report_path is None


def _check_vtraty(tmp_path, vtraty_rows, roster_rows, alf2_rows=()):
    book61 = write_full_book61(tmp_path / "book61.xlsm", {"Втрати": vtraty_rows, "Алф2": list(alf2_rows)})
    oblik = _write_roster(tmp_path / "ОБЛІК.xlsx", roster_rows, header=_WEEK_HEADER)
    return check_addon_mismatches_file(oblik, [book61], report_file_name=str(tmp_path / "mis_match.xlsx"),
                                       ignore_list=())


def test_check_follows_the_status_change_on_the_vtraty_sheet(tmp_path):
    """Рішення користувача (реальні випадки): "Втрати" "полон", "Дата події"
    05.08.2024, "Дата зміни статусу" "з безвісті 24.11.2026" - БЗ до 23.11,
    далі полон; "загибель" "з безвісті 10.11.2026" - БЗ до 09.11, далі Загиб
    (звірка чекала Загиб з 2024 року, а в ОБЛІК для виплат до 10.11 - БЗ).
    Алф2 з поточним статусом від дня самої події цьому не суперечить."""
    result = _check_vtraty(tmp_path, [
        [1, "Підрозділ1", "матрос", "ПЕРШИЙ Перший Перший", "полон", date(2024, 8, 5), "з безвісті 03.10.2026"],
        [2, "Підрозділ1", "матрос", "ДРУГИЙ Другий Другий", "загибель", date(2024, 8, 4), "з безвісті 04.10.2026"],
    ], [
        ["Посада1", "матрос", "ПЕРШИЙ Перший Перший", "БЗ", "БЗ", "полон", "полон", "полон", "полон", "полон"],
        ["Посада2", "матрос", "ДРУГИЙ Другий Другий", "БЗ", "БЗ", "БЗ", "Загиб", "Загиб", "Загиб", "Загиб"],
    ], alf2_rows=[
        [1, "ПЕРШИЙ Перший Перший", "полон", date(2024, 8, 5), None, None],
        [2, "ДРУГИЙ Другий Другий", "загибель", date(2024, 8, 4), None, None],
    ])

    assert result.period_mismatches == [] and result.report_path is None


def test_check_flags_the_new_loss_status_before_the_status_change(tmp_path):
    """До "Дата зміни статусу" чекається попередній статус: полон у Табелі
    раніше - розбіжність з аркушем "Втрати", як і БЗ після зміни."""
    result = _check_vtraty(tmp_path, [
        [1, "Підрозділ1", "матрос", "ПЕРШИЙ Перший Перший", "полон", date(2024, 8, 5), "з безвісті 03.10.2026"],
    ], [
        ["Посада1", "матрос", "ПЕРШИЙ Перший Перший", "БЗ", "полон", "полон", "БЗ", "полон", "полон", "полон"],
    ])

    assert [(r["sources"], _flagged_days([r])) for r in result.period_mismatches] == [(["book61: Втрати"], {2, 4})]
    assert result.period_mismatches[0]["dates"][date(2026, 10, 2)] == ("полон", "БЗ")
    assert result.period_mismatches[0]["dates"][date(2026, 10, 4)] == ("БЗ", "полон")


def test_leave_the_person_did_not_depart_on_is_not_expected(tmp_path):
    """Рішення користувача 23.12.2026 (реальний випадок): на аркуші "ВП"
    відпустка з 03.10, у "Дата прибуття" - "не вибув", бо людина в шпиталі
    (аркуш "ШП" з 01.10, без виписки). Звірка чекала ВП замість ШП. Тепер
    рядок не враховується: ШП у Табелі - не розбіжність, а ВП - розбіжність
    (відпустки не було)."""
    people = ("ПЕРШИЙ Перший Перший", "ДРУГИЙ Другий Другий")
    book61 = write_full_book61(tmp_path / "book61.xlsm", {
        "ВП": [[1, "П1", "матрос", pib, "від", date(2026, 10, 3), date(2026, 10, 20), "не вибув",
                "Перша частина щорічної відпустки"] for pib in people],
        "ШП": [[1, "П1", "матрос", pib, "лік", date(2026, 10, 1), None] for pib in people],
    })
    oblik = _write_roster(tmp_path / "ОБЛІК.xlsx", [
        ["Посада1", "матрос", "ПЕРШИЙ Перший Перший"] + ["ШП"] * 7,
        ["Посада2", "матрос", "ДРУГИЙ Другий Другий", "ШП", "ШП", "ВП", "ВП", "ВП", "ВП", "ВП"],
    ], header=_WEEK_HEADER)

    result = check_addon_mismatches_file(oblik, [book61], report_file_name=str(tmp_path / "mis_match.xlsx"),
                                         ignore_list=())

    [record] = result.period_mismatches
    assert record["roster_pib_raw"] == "ДРУГИЙ Другий Другий"
    assert _flagged_days([record]) == {3, 4, 5, 6, 7}


def test_find_period_mismatches_accepts_any_tabel_status_when_vd_says_not_departed(tmp_path):
    """book61 "ВД", "Виплата" - "не вибув": статус бере Табель, розбіжності
    немає, хоч би що там стояло."""
    path = _write_roster(tmp_path / "ОБЛІК.xlsx", [
        ["Посада1", "сержант", "ПЕРШИЙ Перший Перший", "РВЗ", 30, 100, "ППД", "РВЗ", "РВЗ", "РВЗ"],
    ], header=_WEEK_HEADER)
    timesheet = Timesheet(path, "Табель")
    records = [_period("ПЕРШИЙ Перший Перший", amc.ANY_STATUS, date(2026, 10, 1), date(2026, 10, 4), source_sheet="ВД")]

    assert amc.find_period_mismatches(timesheet, records) == []


def test_statuses_match_accepts_anything_for_the_any_status():
    assert amc._statuses_match(amc.ANY_STATUS, "30") is True
    assert amc._statuses_match(amc.ANY_STATUS, 100) is True


def test_open_arrival_period_without_a_position_is_checked_and_ends_at_the_next_event(tmp_path):
    """Рішення користувача (реальний випадок): ТВО, зарахування, посаду ще
    не прийнято - "РРез" до зарахування, далі відкритий "ППД"; "РРез" у
    Табелі в день зарахування - розбіжність. Відкритий "ППД" накладається
    поверх решти, тож закінчується перед пізнішою подією (відпустка)."""
    path = _write_roster(tmp_path / "ОБЛІК.xlsx", [
        ["Посада1", "матрос", "ПЕРШИЙ Перший Перший", "РРез", "РРез", "РРез", "РРез", "РВЗ", "РВЗ", None],
        ["Посада2", "матрос", "ДРУГИЙ Другий Другий", "ППД", "ППД", "ППД", "ВПС", "ППД", "ППД", "ППД"],
    ], header=_WEEK_HEADER)
    records = [
        _period("ПЕРШИЙ Перший Перший", "РРез", date(2026, 10, 1), date(2026, 10, 3), source_sheet="Прибулі у ВД"),
        _period("ПЕРШИЙ Перший Перший", "ППД", date(2026, 10, 4), None, source_sheet="Прибулі у ВД"),
        _period("ДРУГИЙ Другий Другий", "ППД", date(2026, 10, 1), None, source_sheet="Прибулі у ВД"),
        _period("ДРУГИЙ Другий Другий", "ППД", date(2026, 10, 1), date(2026, 10, 3), source_sheet="ППД"),
        _period("ДРУГИЙ Другий Другий", "ВПС", date(2026, 10, 4), date(2026, 10, 4), source_sheet="ВП"),
        _period("ДРУГИЙ Другий Другий", "ППД", date(2026, 10, 5), None, source_sheet="ППД"),
    ]

    results = amc.find_period_mismatches(Timesheet(path, "Табель"), records)

    assert [r["roster_pib_raw"] for r in results] == ["ПЕРШИЙ Перший Перший"]
    flagged = {d.day: (actual, expected) for d, (actual, expected) in results[0]["dates"].items()
               if not amc._statuses_match(expected, actual)}
    assert flagged == {4: ("РРез", "ППД"), 5: ("РВЗ", "ППД"), 6: ("РВЗ", "ППД")}


def test_find_period_mismatches_gives_rrez_priority_and_resumes_the_parallel_period(tmp_path):
    """Рішення користувача: "РРез" (ТВО, не оплачується)
    переважає паралельний "ППД" на весь свій проміжок, навіть якщо ППД
    почався пізніше; ППД продовжується лише після кінця ТВО."""
    path = _write_roster(tmp_path / "ОБЛІК.xlsx", [
        ["Посада1", "сержант", "ПЕРШИЙ Перший Перший", "РВЗ", "Ррез", "Ррез", "Ррез", "ППД", "ППД", "РВЗ"],
    ], header=_WEEK_HEADER)
    timesheet = Timesheet(path, "Табель")
    records = [
        _period("ПЕРШИЙ Перший Перший", "РРез", date(2026, 10, 2), date(2026, 10, 4), source_sheet="Прибулі у ВД"),
        _period("ПЕРШИЙ Перший Перший", "ППД", date(2026, 10, 3), None, source_sheet="ППД"),
    ]

    results = amc.find_period_mismatches(timesheet, records)

    assert len(results) == 1
    assert results[0]["sources"] == ["book61: Прибулі у ВД", "book61: ППД"]
    assert {d.day: expected for d, (_actual, expected) in results[0]["dates"].items()} == {
        2: "РРез", 3: "РРез", 4: "РРез", 5: "ППД", 6: "ППД", 7: "ППД",
    }


def test_find_period_mismatches_never_duplicates_a_person_within_a_file(tmp_path):
    """Рішення користувача: ПІБ у mis_match.xlsx не
    дублюються, а звіт розділено за addon-файлами: записи однієї людини з
    КІЛЬКОХ аркушів і з різним написанням ПІБ (подвійний пробіл, регістр) -
    ОДИН запис на кожен файл, кожен зі своїм ланцюжком аркушів і лише своїми
    датами."""
    path = _write_roster(tmp_path / "ОБЛІК.xlsx", [
        ["Посада1", "сержант", "ПЕРШИЙ Перший Перший", "ППД", "ППД", "ШП", "ВП", "СЗЧ", "СЗЧ", "РВЗ"],
    ], header=_WEEK_HEADER)
    timesheet = Timesheet(path, "Табель")
    records = [
        _period("ПЕРШИЙ Перший Перший", "ППД", date(2026, 10, 1), date(2026, 10, 2), source_sheet="ППД"),
        _period("ПЕРШИЙ  Перший Перший", "ШП", date(2026, 10, 3), date(2026, 10, 4), source_sheet="ШП"),
        _period("перший перший перший", "СЗЧ", date(2026, 10, 5), None, source_sheet="СЗЧ", source_file="addon2"),
    ]

    results = amc.find_period_mismatches(timesheet, records)

    assert [(r["source_file"], r["sources"], sorted(d.day for d in r["dates"])) for r in results] == [
        ("book61", ["book61: ППД", "book61: ШП"], [1, 2, 3, 4]),
        ("addon2", ["addon2: СЗЧ"], [5, 6, 7]),
    ]


def test_check_addon_mismatches_file_lists_every_person_only_once(tmp_path):
    """Наскрізна перевірка самого mis_match.xlsx (рішення користувача: ПІБ не мають дублюватись у файлі): людина з
    ППД/ШП/СЗЧ-періодами, що перекриваються, й іще одним ШП-записом з іншим
    написанням ПІБ - ОДИН рядок "book61: ППД -> book61: ШП -> book61: СЗЧ";
    людина з двома рядками Алф2 "самостріл" - ОДИН раз у "Застереження".
    В обох аркушах - ПІДРОЗДІЛ людини з Табеля."""
    oblik = _write_roster(tmp_path / "ОБЛІК.xlsx", [
        ["Підрозділ1", "Посада1", "сержант", "ПЕРШИЙ Перший Перший", "ППД", "ППД", "ШП", "ШП", "ШП", "СЗЧ", "РВЗ"],
        ["Підрозділ2", "Посада2", "матрос", "ДРУГИЙ Другий Другий", "РВЗ", "ВП", "ВП", "РВЗ", "РВЗ", "РВЗ", "РВЗ"],
    ], header=["ПІДРОЗДІЛ"] + _WEEK_HEADER)
    book61 = write_full_book61(tmp_path / "book61.xlsm", {
        "ППД": [[1, "Підрозділ1", "сержант", "ПЕРШИЙ Перший Перший", "ППД", date(2026, 8, 13), "у лік з 04.10.2026"]],
        "ШП": [
            [1, "Підрозділ1", "сержант", "ПЕРШИЙ Перший Перший", "лік", date(2026, 10, 3), date(2026, 10, 6)],
            [2, "Підрозділ1", "сержант", "ПЕРШИЙ  Перший Перший", "лік", date(2026, 9, 1), date(2026, 9, 5)],
        ],
        "СЗЧ": [[1, "Підрозділ1", "сержант", "ПЕРШИЙ Перший Перший", "СЗЧ", date(2026, 10, 6)]],
        "ВП": [[1, "Підрозділ1", "матрос", "ДРУГИЙ Другий Другий", "від", date(2026, 10, 2), None, date(2026, 10, 5),
                "Перша частина щорічної відпустки"]],
        "Алф2": [
            [1, "ДРУГИЙ Другий Другий", "самостріл", None, None, None],
            [2, "ДРУГИЙ Другий Другий", "самостріл", None, None, None],
        ],
    })
    report = str(tmp_path / "mis_match.xlsx")

    result = check_addon_mismatches_file(oblik, [book61], report_file_name=report)

    assert result.report_path == report
    assert result.checked_files == [book61] and result.unrecognized_files == []
    wb = load_workbook(report)
    assert wb.sheetnames == ["book61", "Застереження"]
    ws = wb["book61"]
    assert [ws.cell(row=1, column=c).value for c in (1, 2, 3)] == ["Джерело", "Підрозділ", "ПІБ"]
    pib_rows = {
        normalize_name(ws.cell(row=r, column=3).value): r
        for r in range(2, ws.max_row + 1) if ws.cell(row=r, column=3).value not in (None, "—")
    }
    pib_counts = Counter(
        normalize_name(ws.cell(row=r, column=3).value)
        for r in range(2, ws.max_row + 1) if ws.cell(row=r, column=3).value not in (None, "—")
    )
    assert pib_counts == Counter({"ПЕРШИЙ ПЕРШИЙ ПЕРШИЙ": 1, "ДРУГИЙ ДРУГИЙ ДРУГИЙ": 1})
    first_row = pib_rows["ПЕРШИЙ ПЕРШИЙ ПЕРШИЙ"]
    assert ws.cell(row=first_row + 1, column=1).value == "book61: ППД -> book61: ШП -> book61: СЗЧ"
    assert ws.cell(row=first_row, column=2).value == "Підрозділ1"
    assert ws.cell(row=pib_rows["ДРУГИЙ ДРУГИЙ ДРУГИЙ"], column=2).value == "Підрозділ2"

    warn_ws = wb["Застереження"]
    warn_rows = [
        (warn_ws.cell(row=r, column=1).value, warn_ws.cell(row=r, column=2).value)
        for r in range(2, warn_ws.max_row + 1)
    ]
    assert warn_rows == [("Підрозділ2", "ДРУГИЙ Другий Другий")]


def test_find_period_mismatches_merges_multiple_records_for_the_same_person_and_sheet(tmp_path):
    path = _write_roster(tmp_path / "ОБЛІК.xlsx", [
        ["Посада1", "сержант", "ПЕРШИЙ Перший Перший", "РВЗ", "ВП", "РВЗ"],
    ])
    timesheet = Timesheet(path, "Табель")
    records = [
        _period("ПЕРШИЙ Перший Перший", "ВП", date(2026, 7, 1), date(2026, 7, 1)),
        _period("ПЕРШИЙ Перший Перший", "ВП", date(2026, 7, 3), date(2026, 7, 3)),
    ]

    results = amc.find_period_mismatches(timesheet, records)

    assert len(results) == 1
    assert results[0]["dates"] == {
        date(2026, 7, 1): ("РВЗ", "ВП"),
        date(2026, 7, 3): ("РВЗ", "ВП"),
    }


def test_find_period_mismatches_treats_bpshp_vpbp_as_a_non_mismatch(tmp_path):
    path = _write_roster(tmp_path / "ОБЛІК.xlsx", [
        ["Посада1", "сержант", "ПЕРШИЙ Перший Перший", "ВПБП", "РВЗ", "РВЗ"],
    ])
    timesheet = Timesheet(path, "Табель")
    records = [_period("ПЕРШИЙ Перший Перший", "БПШП", date(2026, 7, 1), date(2026, 7, 1), source_sheet="ШП")]

    assert amc.find_period_mismatches(timesheet, records) == []


def test_find_period_mismatches_treats_payment_converted_value_as_a_non_mismatch(tmp_path):
    """Реальний випадок: output/ОБЛІК.xlsx вже "для виплат" - клітинка
    каже "100_БПШП" (число 10 - аналогічно для "ВД") замість буквального
    book61-статусу "БПШП"."""
    path = _write_roster(tmp_path / "ОБЛІК.xlsx", [
        ["Посада1", "сержант", "ПЕРШИЙ Перший Перший", "100_БПШП", "РВЗ", "РВЗ"],
    ])
    timesheet = Timesheet(path, "Табель")
    records = [_period("ПЕРШИЙ Перший Перший", "БПШП", date(2026, 7, 1), date(2026, 7, 1), source_sheet="ШП")]

    assert amc.find_period_mismatches(timesheet, records) == []


def test_find_period_mismatches_still_flags_10_vs_navch_as_a_genuine_mismatch(tmp_path):
    """Застереження користувача: "10" еквівалентний "ВД", АЛЕ якщо book61
    очікує саме "Навч" - число 10 в Табелі МАЄ лишатись розбіжністю."""
    path = _write_roster(tmp_path / "ОБЛІК.xlsx", [
        ["Посада1", "сержант", "ПЕРШИЙ Перший Перший", 10, "РВЗ", "РВЗ"],
    ])
    timesheet = Timesheet(path, "Табель")
    records = [_period("ПЕРШИЙ Перший Перший", "Навч", date(2026, 7, 1), date(2026, 7, 1), source_sheet="ВД")]

    results = amc.find_period_mismatches(timesheet, records)

    assert len(results) == 1
    assert results[0]["dates"] == {date(2026, 7, 1): (10, "Навч")}


def test_find_period_mismatches_without_any_date_columns_overlapping_is_empty(tmp_path):
    path = _write_roster(tmp_path / "ОБЛІК.xlsx", [
        ["Посада1", "сержант", "ПЕРШИЙ Перший Перший", "РВЗ", "РВЗ", "РВЗ"],
    ])
    timesheet = Timesheet(path, "Табель")
    records = [_period("ПЕРШИЙ Перший Перший", "ВП", date(2020, 1, 1), date(2020, 1, 2))]

    assert amc.find_period_mismatches(timesheet, records) == []


# --- unmapped_people_in_roster -------------------------------------------------

def test_unmapped_people_in_roster_keeps_only_people_present_in_the_tabel(tmp_path):
    """Те саме правило, що й для періодів: кого немає в Табелі, той не
    потрапляє в mis_match.xlsx навіть як застереження."""
    path = _write_roster(tmp_path / "ОБЛІК.xlsx", [
        ["Посада1", "сержант", "ПЕРШИЙ Перший Перший", "РВЗ", "РВЗ", "РВЗ"],
    ])
    timesheet = Timesheet(path, "Табель")
    unmapped_people = [
        {"pib_raw": "ПЕРШИЙ Перший Перший", "alf2_status": "самостріл"},
        {"pib_raw": "ВІДСУТНІЙ Відсутній Відсутній", "alf2_status": "самостріл"},
    ]

    kept = amc.unmapped_people_in_roster(timesheet, unmapped_people)

    assert [p["pib_raw"] for p in kept] == ["ПЕРШИЙ Перший Перший"]


def test_unmapped_people_in_roster_lists_each_person_once():
    """Алф2 може мати кілька рядків з тим самим ПІБ - у "Застереження"
    людина МАЄ бути один раз."""
    class _Roster:
        label_columns = {}

        def person_rows(self):
            return {"ПЕРШИЙ ПЕРШИЙ ПЕРШИЙ": 2}

    unmapped_people = [
        {"pib_raw": "ПЕРШИЙ Перший Перший", "alf2_status": "самостріл"},
        {"pib_raw": "ПЕРШИЙ  Перший Перший", "alf2_status": "самостріл"},
    ]

    assert len(amc.unmapped_people_in_roster(_Roster(), unmapped_people)) == 1


# --- write_addon_mismatch_report ----------------------------------------------

def test_write_addon_mismatch_report_returns_none_when_nothing_to_report(tmp_path):
    assert amc.write_addon_mismatch_report([], [], str(tmp_path / "mis_match.xlsx")) is None


def test_write_addon_mismatch_report_writes_period_mismatches_and_warnings(tmp_path):
    period_mismatches = [{
        "source_file": "book61",
        "sources": ["book61: ВП"], "roster_pidrozdil": "Підрозділ1",
        "roster_pib_raw": "ПЕРШИЙ Перший Перший", "addon_pib_raw": "ПЕРШИЙ Перший Перший",
        "dates": {date(2026, 7, 1): ("РВЗ", "ВП")},
    }]
    unmapped_people = [{"pib_raw": "ТРЕТІЙ Третій Третій", "alf2_status": "самостріл", "roster_pidrozdil": "Підрозділ3"}]
    output_path = str(tmp_path / "mis_match.xlsx")

    result = amc.write_addon_mismatch_report(period_mismatches, unmapped_people, output_path)

    assert result == output_path
    wb = load_workbook(output_path)
    assert wb.sheetnames == ["book61", "Застереження"]
    ws = wb["book61"]
    assert [ws.cell(row=1, column=c).value for c in (1, 2, 3)] == ["Джерело", "Підрозділ", "ПІБ"]
    assert ws.cell(row=2, column=1).value == "Табель (ОБЛІК.xlsx)"
    assert ws.cell(row=3, column=1).value == "book61: ВП"
    assert ws.cell(row=2, column=2).value == "Підрозділ1"
    assert "B2:B3" in {str(merged) for merged in ws.merged_cells.ranges}
    assert ws.cell(row=2, column=3).value == "ПЕРШИЙ Перший Перший"

    warn_ws = wb["Застереження"]
    assert [warn_ws.cell(row=1, column=c).value for c in (1, 2)] == ["Підрозділ", "ПІБ (book61)"]
    assert (warn_ws.cell(row=2, column=1).value, warn_ws.cell(row=2, column=2).value) == (
        "Підрозділ3", "ТРЕТІЙ Третій Третій",
    )


def test_write_addon_mismatch_report_shows_a_placeholder_when_the_tabel_has_no_pidrozdil(tmp_path):
    period_mismatches = [{
        "source_file": "book61",
        "sources": ["book61: ВП"], "roster_pidrozdil": None,
        "roster_pib_raw": "ПЕРШИЙ Перший Перший", "addon_pib_raw": "ПЕРШИЙ Перший Перший",
        "dates": {date(2026, 7, 1): ("РВЗ", "ВП")},
    }]
    output_path = str(tmp_path / "mis_match.xlsx")

    amc.write_addon_mismatch_report(period_mismatches, [], output_path)

    assert load_workbook(output_path)["book61"].cell(row=2, column=2).value == "—"


def test_write_addon_mismatch_report_writes_only_warnings_when_no_period_mismatches(tmp_path):
    unmapped_people = [{"pib_raw": "ДРУГИЙ Другий Другий", "alf2_status": "самостріл", "roster_pidrozdil": None}]
    output_path = str(tmp_path / "mis_match.xlsx")

    result = amc.write_addon_mismatch_report([], unmapped_people, output_path)

    assert result == output_path
    wb = load_workbook(output_path)
    assert "Застереження" in wb.sheetnames


def test_write_addon_mismatch_report_renders_the_sheet_chain_as_the_source_label(tmp_path):
    """Рішення користувача: колонка "Джерело" показує ЛАНЦЮЖОК
    аркушів book61 у тому порядку, в якому вони змінюють одне одного на
    шкалі людини: "book61: ППД -> book61: ШП -> book61: СЗЧ"."""
    period_mismatches = [{
        "source_file": "book61",
        "sources": ["book61: ППД", "book61: ШП", "book61: СЗЧ"], "roster_pidrozdil": "Підрозділ1",
        "roster_pib_raw": "ПЕРШИЙ Перший Перший", "addon_pib_raw": "ПЕРШИЙ Перший Перший",
        "dates": {date(2026, 10, 8): ("РВЗ", "СЗЧ")},
    }]
    output_path = str(tmp_path / "mis_match.xlsx")

    amc.write_addon_mismatch_report(period_mismatches, [], output_path)

    wb = load_workbook(output_path)
    ws = wb["book61"]
    assert ws.cell(row=3, column=1).value == "book61: ППД -> book61: ШП -> book61: СЗЧ"


def test_addon_files_lists_excel_books_without_lock_files(tmp_path):
    folder = tmp_path / "addons"
    folder.mkdir()
    for name in ("b.xlsx", "a.xlsm", "~$b.xlsx", "notes.txt"):
        (folder / name).write_text("x")
    assert [os.path.basename(path) for path in addon_files(str(folder))] == ["a.xlsm", "b.xlsx"]


def test_check_addon_mismatches_file_puts_each_addon_file_on_its_own_sheet(tmp_path):
    """Рішення користувача: mis_match.xlsx розділено на аркуші з
    назвами addon-файлів: шкала людини одна (book61 + ЦВС), але кожна дата -
    на аркуші файлу, чий запис її визначив, ланцюжок "Джерело" - лише цього
    файлу; звірений файл без розбіжностей - аркуш із написом. День виписки
    (ЦВС, аркуш лікування) з РВЗ у Табелі - не розбіжність. Книга, тип якої не
    розпізнано (чи це взагалі не Excel), пропускається й повертається окремо."""
    oblik = _write_roster(tmp_path / "ОБЛІК.xlsx", [
        ["Підрозділ1", "Посада1", "сержант", "ПЕРШИЙ Перший Перший", "ППД", "РВЗ", "ШП", "ВП", "РВЗ", "РВЗ", "РВЗ"],
        ["Підрозділ2", "Посада2", "матрос", "ДРУГИЙ Другий Другий", "РВЗ", "РВЗ", "РВЗ", "РВЗ", "РВЗ", "РВЗ", "РВЗ"],
    ], header=["ПІДРОЗДІЛ"] + _WEEK_HEADER)
    book61 = write_full_book61(tmp_path / "book61.xlsm", {
        "ППД": [[1, "Підрозділ1", "сержант", "ПЕРШИЙ Перший Перший", "ППД", date(2026, 8, 13), "у лік з 03.10.2026"]],
    })
    cvs = write_cvs(tmp_path / "cvs.xlsx", {
        MEDICAL_SHEET: [[None, 1, "Підрозділ1", "сержант", "ПЕРШИЙ Перший Перший", "соматика", datetime(2026, 10, 3),
                         "Лікарня", "№1", datetime(2026, 10, 5)]],
    })
    cvs2 = write_cvs(tmp_path / "cvs2.xlsx", {
        VLK_SHEET: [[1, "ДРУГИЙ Другий Другий", "матрос", None, datetime(2026, 10, 2), None, "придатний"]],
    })
    junk = tmp_path / "junk.xlsx"
    junk_wb = Workbook()
    junk_wb.worksheets[0].append(["ПІБ", "Щось інше"])
    junk_wb.save(str(junk))
    broken = tmp_path / "broken.xlsx"
    broken.write_text("не книга")
    report = str(tmp_path / "mis_match.xlsx")

    result = check_addon_mismatches_file(oblik, [book61, cvs, cvs2, str(junk), str(broken)], report_file_name=report)

    assert result.checked_files == [book61, cvs, cvs2]
    assert result.unrecognized_files == [str(junk), str(broken)]
    # 04.10 "ВП" у Табелі - ще й на аркуші book61: у book61 немає запису "ВП"
    # (ADDON_REQUIRED_SHEETS).
    assert [(r["source_file"], r["roster_pib_raw"], r["sources"]) for r in result.period_mismatches] == [
        ("book61", "ПЕРШИЙ Перший Перший", ["book61: ППД", "book61: ВП"]),
        ("cvs", "ПЕРШИЙ Перший Перший", ["cvs: СОМАТИКА-ПОРАНЕНІ"]),
    ]
    bad_days = [
        [d.day for d, (actual, expected) in record["dates"].items() if not amc._statuses_match(expected, actual)]
        for record in result.period_mismatches
    ]
    assert bad_days == [[2, 4], [4]]

    wb = load_workbook(report)
    # cvs2 звірено, але розбіжностей з ним немає - аркуша для нього немає.
    assert wb.sheetnames == ["book61", "cvs"]
    assert wb["book61"].cell(row=3, column=1).value == "book61: ППД -> book61: ВП"
    assert wb["cvs"].cell(row=3, column=1).value == "cvs: СОМАТИКА-ПОРАНЕНІ"
    header_dates = [wb["cvs"].cell(row=1, column=c).value for c in range(5, 9)]
    assert [value.day for value in header_dates if isinstance(value, datetime)] == [3, 4, 5]
    assert header_dates[3] is None  # лише три дати


def test_sheet_titles_follow_excel_rules_and_stay_unique():
    used = set()
    assert amc._sheet_title("a/b:c*?[x]\\y", used) == "a_b_c___x__y"
    assert len(amc._sheet_title("Б" * 40, used)) == 31
    assert amc._sheet_title("book61", used) == "book61"
    assert amc._sheet_title("BOOK61", used) == "BOOK61 (2)"


def test_non_combat_treatment_accepts_any_of_its_statuses():
    """Рішення користувача: не бойове лікування з книги ЦВС - у
    Табелі ШП, ЛМР або ВПСЗ (і їхні форми в ОБЛІК для виплат, напр. 10_МЕД);
    бойове (БПШП) чи РВЗ - розбіжність; в обидва боки (звірка книг між собою)."""
    from constants import ADDON_NON_COMBAT_TREATMENT_STATUS as non_combat
    for actual in ("ШП", "ЛМР", "ВПСЗ"):
        assert amc._statuses_match(non_combat, actual) and amc._statuses_match(actual, non_combat)
    assert amc._statuses_match(non_combat, "10_МЕД")
    for actual in ("БПШП", "РВЗ", 100):
        assert not amc._statuses_match(non_combat, actual)
    assert not amc._statuses_match("БПШП", non_combat)


def test_open_non_combat_treatment_takes_the_end_from_another_books_hospital_stay():
    """Відкритий запис ЦВС "ШП/ЛМР/ВПСЗ" бере кінець того самого епізоду з
    іншої книги (book61 "ШП"), як раніше відкритий "ШП"."""
    from constants import ADDON_NON_COMBAT_TREATMENT_STATUS as non_combat
    cvs = {"pib_raw": "ПЕРШИЙ Перший Перший", "status": non_combat, "start_date": date(2026, 10, 10),
           "end_date": None, "source_sheet": "СОМАТИКА", "arrival_date": None}
    book61 = {"pib_raw": "ПЕРШИЙ Перший Перший", "status": "ШП", "start_date": date(2026, 10, 10),
              "end_date": date(2026, 10, 15), "source_sheet": "ШП", "arrival_date": date(2026, 10, 15)}
    assert amc._known_end_of_open_period(cvs, [cvs, book61]) == date(2026, 10, 15)


def test_leave_in_tabel_must_be_covered_by_a_book61_vp_record(tmp_path):
    """Рішення користувача (реальний випадок): у Табелі ВПСЗ до
    кінця тижня, а запис "ВП" book61 закінчився раніше - дні після нього -
    розбіжність на аркуші book61 ("немає запису на аркуші ВП"), хоча жодна
    книга в ці дні нічого не очікує. Людина з відпусткою в Табелі й без
    жодного запису в addons - теж. Без book61 серед книг - не перевіряється."""
    oblik = _write_roster(tmp_path / "ОБЛІК.xlsx", [
        ["Посада1", "сержант", "ПЕРШИЙ Перший Перший", "ВПСЗ", "ВПСЗ", "ВПСЗ", "ВПСЗ", "РВЗ", "РВЗ", "РВЗ"],
        ["Посада2", "матрос", "ДРУГИЙ Другий Другий", "РВЗ", "ВП", "ВП", "РВЗ", "РВЗ", "РВЗ", "РВЗ"],
        ["Посада3", "матрос", "ТРЕТІЙ Третій Третій", "ВП", "ВП", "РВЗ", "РВЗ", "РВЗ", "РВЗ", "РВЗ"],
    ], header=_WEEK_HEADER)
    timesheet = Timesheet(oblik, "Табель")
    records = [
        _period("ПЕРШИЙ Перший Перший", "ВПСЗ", date(2026, 9, 13), date(2026, 10, 2)),
        _period("ТРЕТІЙ Третій Третій", "ВП", date(2026, 9, 25), date(2026, 10, 2)),
    ]

    results = amc.find_period_mismatches(timesheet, records, files_by_kind={"book61": "book61"})

    no_record = "немає запису на аркуші ВП"
    assert {r["roster_pib_raw"]: {d.day: pair for d, pair in r["dates"].items() if pair[1] == no_record}
            for r in results} == {
        "ПЕРШИЙ Перший Перший": {3: ("ВПСЗ", no_record), 4: ("ВПСЗ", no_record)},
        "ДРУГИЙ Другий Другий": {2: ("ВП", no_record), 3: ("ВП", no_record)},
    }
    assert all(r["source_file"] == "book61" and "book61: ВП" in r["sources"] for r in results)
    assert amc.find_period_mismatches(timesheet, records) == []  # без book61 - не перевіряється


def test_tracked_statuses_without_any_addon_record_are_shown(tmp_path):
    """Рішення користувача: "теж їх відображати, враховуючи
    попередні правила": статус Табеля, який веде книга addons, у день, коли
    ЖОДНА книга нічого не каже, - розбіжність "немає запису на аркуші ..." на
    аркуші відповідної книги (ШП - book61 "ШП", Адап - журнал; полон - book61
    "Алф2"); запис будь-якої книги цього дня -
    звичайна звірка (ЦВС "ШП/ЛМР/ВПСЗ" і ШП у Табелі - збіг); статус, якого не
    веде жодна книга (РТГр), і книга, якої немає серед звірених, - не
    перевіряються."""
    from constants import ADDON_NON_COMBAT_TREATMENT_STATUS
    oblik = _write_roster(tmp_path / "ОБЛІК.xlsx", [
        ["Посада1", "сержант", "ПЕРШИЙ Перший Перший", "ШП", "ШП", "ШП", "РВЗ", "РВЗ", "РВЗ", "РВЗ"],
        ["Посада2", "матрос", "ДРУГИЙ Другий Другий", "Адап", "Адап", "РВЗ", "РВЗ", "РВЗ", "РВЗ", "РВЗ"],
        ["Посада3", "матрос", "ТРЕТІЙ Третій Третій", "полон", "полон", "полон", "полон", "полон", "полон", "полон"],
        ["Посада4", "матрос", "ЧЕТВЕРТИЙ Четвертий Четвертий", "РТГр", "РТГр", "РВЗ", "РВЗ", "РВЗ", "РВЗ", "РВЗ"],
    ], header=_WEEK_HEADER)
    timesheet = Timesheet(oblik, "Табель")
    records = [
        # ПЕРШИЙ: 01-02 - ЦВС (не бойове) - збіг; 03 - жодного запису.
        _period("ПЕРШИЙ Перший Перший", ADDON_NON_COMBAT_TREATMENT_STATUS, date(2026, 10, 1), date(2026, 10, 2),
                "СОМАТИКА", "cvs"),
    ]
    no_record = lambda sheet: f"немає запису на аркуші {sheet}"

    results = amc.find_period_mismatches(timesheet, records, files_by_kind={"book61": "book61", "journal": "journal"})

    assert sorted((r["source_file"], r["roster_pib_raw"], sorted((d.day, e) for d, (a, e) in r["dates"].items()))
                  for r in results) == [
        ("book61", "ПЕРШИЙ Перший Перший", [(3, no_record("ШП"))]),
        ("book61", "ТРЕТІЙ Третій Третій", [(day, no_record("Алф2")) for day in range(1, 8)]),
        ("journal", "ДРУГИЙ Другий Другий", [(1, no_record("Адаптація")), (2, no_record("Адаптація"))]),
    ]
    only_book61 = amc.find_period_mismatches(timesheet, records, files_by_kind={"book61": "book61"})
    assert "ДРУГИЙ Другий Другий" not in {r["roster_pib_raw"] for r in only_book61}  # журналу немає


def test_captivity_must_also_be_on_the_cvs_captivity_sheet(tmp_path):
    """Рішення користувача (реальний випадок): у Табелі полон, book61 показував
    свою розбіжність, а що в ЦВС людини на аркуші "В полоні" немає, не було
    видно ніде. Тепер ЦВС "В полоні" - завжди, хоч би що казали інші книги
    (розбіжність - на аркуші звіту ЦВС), а book61 "Алф2", як і раніше, - лише в
    дні без жодного запису."""
    oblik = _write_roster(tmp_path / "ОБЛІК.xlsx", [
        ["Посада1", "сержант", "ПЕРШИЙ Перший Перший"] + ["полон"] * 7,
        ["Посада2", "матрос", "ДРУГИЙ Другий Другий"] + ["полон"] * 7,
        ["Посада3", "матрос", "ТРЕТІЙ Третій Третій"] + ["полон"] * 7,
    ], header=_WEEK_HEADER)
    timesheet = Timesheet(oblik, "Табель")
    records = [
        # ПЕРШИЙ: полон знає лише book61.
        _period("ПЕРШИЙ Перший Перший", "полон", date(2026, 9, 1), None, "Алф2", "book61"),
        # ДРУГИЙ: полон в обох книгах.
        _period("ДРУГИЙ Другий Другий", "полон", date(2026, 9, 1), None, "Алф2", "book61"),
        _period("ДРУГИЙ Другий Другий", "полон", date(2026, 9, 1), None, "В полоні", "ЦВС"),
        # ТРЕТІЙ: жодного запису.
    ]
    no_record = lambda sheet: f"немає запису на аркуші {sheet}"

    results = amc.find_period_mismatches(timesheet, records, files_by_kind={"book61": "book61", "cvs": "ЦВС"})

    assert sorted((r["source_file"], r["roster_pib_raw"], sorted({e for _a, e in r["dates"].values()}), len(r["dates"]))
                  for r in results) == [
        ("book61", "ТРЕТІЙ Третій Третій", [no_record("Алф2")], 7),
        ("ЦВС", "ПЕРШИЙ Перший Перший", [no_record("В полоні")], 7),
        ("ЦВС", "ТРЕТІЙ Третій Третій", [no_record("В полоні")], 7),
    ]
    # Книги ЦВС серед звірених немає - її й не вимагаємо.
    without_cvs = amc.find_period_mismatches(timesheet, records, files_by_kind={"book61": "book61"})
    assert {r["source_file"] for r in without_cvs} == {"book61"}


def _check_return_from_captivity(tmp_path, shp_rows, roster_rows):
    """book61 лише з рядками аркуша "ШП" (з колонкою, де в реальній книзі
    пишуть "після полону"); Табель - 01.10-07.10."""
    book61 = write_book61(tmp_path / "book61.xlsm", {
        **{name: (header, []) for name, header in ALL_SHEET_HEADERS.items()},
        "ШП": (ALL_SHEET_HEADERS["ШП"] + ["Форма №001/о Дата, 300"], shp_rows),
    })
    oblik = _write_roster(tmp_path / "ОБЛІК.xlsx", roster_rows, header=_WEEK_HEADER)
    return check_addon_mismatches_file(oblik, [book61], report_file_name=str(tmp_path / "mis_match.xlsx"),
                                       ignore_list=())


def test_days_before_treatment_after_captivity_are_captivity(tmp_path):
    """Рішення користувача 23.12.2026 (реальний випадок): book61 "ШП", рядок
    "після полону", "Дата вибуття" 04.10, інших записів людини немає; у Табелі
    полон по 03.10 (будь-яке написання). Звірка писала "немає запису на аркуші
    Алф2". Тепер усе до дати вибуття - полон, а з неї - ШП, БПШП чи ДТЛ (і
    100_БПШП ОБЛІК для виплат), хоч би що казав "БЧС"."""
    result = _check_return_from_captivity(tmp_path, [
        [1, "П1", "матрос", "ПЕРШИЙ Перший Перший", "ЛП", date(2026, 10, 4), None, "після полону"],
        [2, "П1", "матрос", "ДРУГИЙ Другий Другий", "лік", date(2026, 10, 4), date(2026, 10, 7), "після полону"],
    ], [
        ["Посада1", "матрос", "ПЕРШИЙ Перший Перший", "ПОЛОН", "полон", "полон", "БПШП", "ШП", "ДТЛ", "100_БПШП"],
        ["Посада2", "матрос", "ДРУГИЙ Другий Другий", "полон", "полон", "полон", "ШП", "БПШП", "ДТЛ", "ДТЛ"],
    ])

    assert result.period_mismatches == [] and result.report_path is None


def test_other_status_before_return_from_captivity_is_a_mismatch(tmp_path):
    """До "Дата вибуття" рядка "після полону" чекається полон (джерело - "ШП
    (до прибуття з полону)"), а з неї - вже лікування: РВЗ 01-02.10 і полон
    04.10 - розбіжності."""
    result = _check_return_from_captivity(tmp_path, [
        [1, "П1", "матрос", "ПЕРШИЙ Перший Перший", "ЛП", date(2026, 10, 4), None, "після полону"],
    ], [
        ["Посада1", "матрос", "ПЕРШИЙ Перший Перший", "РВЗ", "РВЗ", "полон", "полон", "БПШП", "БПШП", "БПШП"],
    ])

    [record] = result.period_mismatches
    assert _flagged_days([record]) == {1, 2, 4}
    assert record["sources"] == ["book61: ШП (до прибуття з полону)", "book61: ШП"]
    assert record["dates"][date(2026, 10, 1)] == ("РВЗ", "полон")


def test_captivity_before_return_ends_before_the_earliest_treatment_after_captivity():
    """Полон - з першого звіреного дня до дня перед найранішим лікуванням
    "після полону" (позначку буває переписано й у рядок переведення до іншого
    шпиталю). Повернення не пізніше першого звіреного дня - нічого не
    додається."""
    from constants import ADDON_AFTER_CAPTIVITY_TREATMENT_STATUS as after_captivity

    first = {**_period("ПЕРШИЙ Перший Перший", after_captivity, date(2026, 10, 4), date(2026, 10, 5), "ШП"),
             "after_captivity": True}
    transfer = {**_period("ПЕРШИЙ Перший Перший", after_captivity, date(2026, 10, 6), None, "ШП"),
                "after_captivity": True}
    other = _period("ПЕРШИЙ Перший Перший", "полон", date(2024, 8, 1), None, "В полоні", "ЦВС")

    *kept, captivity = amc._with_captivity_before_return([other, transfer, first], date(2026, 10, 1))

    assert kept == [other, transfer, first]
    assert {key: captivity[key] for key in ("status", "start_date", "end_date", "source_sheet", "source_file")} == {
        "status": "полон", "start_date": date(2026, 10, 1), "end_date": date(2026, 10, 3),
        "source_sheet": "ШП (до прибуття з полону)", "source_file": "book61",
    }
    assert amc._with_captivity_before_return([first], date(2026, 10, 4)) == [first]
    assert amc._with_captivity_before_return([other], date(2026, 10, 1)) == [other]


def _check_transfer_on_alf2(tmp_path, order_day):
    """Табель: ПРВДБ лише 07.10. Книга: той самий статус на Алф2, дата наказу -
    справжня дата Excel. Повертає розбіжні дні."""
    oblik = _write_roster(tmp_path / "ОБЛІК.xlsx", [
        ["Посада1", "матрос", "ПЕРШИЙ Перший Перший", "РВЗ", "РВЗ", "РВЗ", "РВЗ", "РВЗ", "РВЗ", "ПРВДБ"],
    ], header=_WEEK_HEADER)
    book61 = write_full_book61(tmp_path / "book61.xlsm", {"Алф2": [
        [1, "ПЕРШИЙ Перший Перший", "переведений в середині бригади", date(2026, 9, 11), None, datetime(2026, 10, order_day)],
    ]})
    result = check_addon_mismatches_file(oblik, [book61], report_file_name=str(tmp_path / "mis_match.xlsx"))
    return [
        (day.day, actual, expected) for record in result.period_mismatches
        for day, (actual, expected) in record["dates"].items() if not amc._statuses_match(expected, actual)
    ]


def test_transfer_with_a_real_date_cell_on_alf2_is_not_reported_as_missing(tmp_path):
    """Реальний випадок: у Табелі ПРВДБ 31.10, на Алф2 "переведений в середині
    бригади" і дата 31.10.2026, а звіт писав "немає запису на аркуші Алф2"."""
    assert _check_transfer_on_alf2(tmp_path, order_day=7) == []


def test_transfer_date_on_alf2_is_compared_with_the_timesheet(tmp_path):
    """Запис справді звіряється, а не просто гасить зворотну перевірку."""
    assert _check_transfer_on_alf2(tmp_path, order_day=6) == [(6, "РВЗ", "ПРВДБ")]


def test_killed_on_alf2_allows_bz_until_the_death_certificate(tmp_path):
    """Правило книги ЦВС (рішення користувача): "Загиб" - лише з
    дати лікарського свідоцтва. Реальний випадок: Алф2 - "загибель" з 2024
    (без свідоцтва), ЦВС - Загиб з 05.10 (свідоцтво), у Табелі БЗ до 04.10,
    далі Загиб - не розбіжність. Число в Табелі без відомого статусу за ним
    (10 - і ВД, і ППД...) у зворотну перевірку не йде."""
    from constants import ADDON_KILLED_WITHOUT_CERTIFICATE_STATUS
    oblik = _write_roster(tmp_path / "ОБЛІК.xlsx", [
        ["Посада1", "сержант", "ПЕРШИЙ Перший Перший", "БЗ", "БЗ", "БЗ", "БЗ", "Загиб", "Загиб", "Загиб"],
        ["Посада2", "матрос", "ДРУГИЙ Другий Другий", 10, 10, "РВЗ", "РВЗ", "РВЗ", "РВЗ", "РВЗ"],
    ], header=_WEEK_HEADER)
    records = [
        _period("ПЕРШИЙ Перший Перший", ADDON_KILLED_WITHOUT_CERTIFICATE_STATUS, date(2024, 8, 6), None, "Алф2"),
        _period("ПЕРШИЙ Перший Перший", "Загиб", date(2026, 10, 5), None, "Загиблі-200", "cvs"),
    ]

    assert amc.find_period_mismatches(Timesheet(oblik, "Табель"), records, files_by_kind={"book61": "book61"}) == []


def test_report_has_no_gaps_dates_compared_elsewhere_show_the_tabel_value_in_grey(tmp_path):
    """Рішення користувача (реальний випадок: ВПСЗ | порожньо |
    ВПСЗ): дата, яку визначила інша книга (її аркуш) чи жодна, - не порожні
    клітинки, а значення Табеля в сірій об'єднаній клітинці."""
    d1, d2, d3 = date(2026, 10, 8), date(2026, 10, 9), date(2026, 10, 10)
    tabel = {d1: "ВПСЗ", d2: "10_МЕД", d3: "ВПСЗ"}
    records = [
        {"source_file": "book61", "sources": ["book61: ВП"], "roster_pidrozdil": "Підрозділ1",
         "roster_pib_raw": "ПЕРШИЙ Перший Перший", "addon_pib_raw": "ПЕРШИЙ Перший Перший",
         "dates": {d1: ("ВПСЗ", "ВПСЗ"), d3: ("ВПСЗ", "ВП")}, "tabel_values": tabel},
        {"source_file": "book61", "sources": ["book61: ВП"], "roster_pidrozdil": "Підрозділ1",
         "roster_pib_raw": "ДРУГИЙ Другий Другий", "addon_pib_raw": "ДРУГИЙ Другий Другий",
         "dates": {d2: ("РВЗ", "ВП")}, "tabel_values": {d1: None, d2: "РВЗ", d3: "РВЗ"}},
    ]
    path = str(tmp_path / "mis_match.xlsx")

    amc.write_addon_mismatch_report(records, [], path, source_files=["book61"])

    ws = load_workbook(path)["book61"]
    assert [ws.cell(row=1, column=c).value for c in (5, 6, 7)] == [datetime(2026, 10, d) for d in (8, 9, 10)]
    gap = ws.cell(row=2, column=6)
    assert (gap.value, gap.fill.fgColor.rgb) == ("10_МЕД", "FFF2F2F2")
    merged = {str(rng) for rng in ws.merged_cells.ranges}
    assert "F2:F3" in merged
    assert ws.cell(row=4, column=5).value == "—" and "E4:E5" in merged  # Табель порожній
    assert all(ws.cell(row=row, column=col).value is not None for row in (2, 4) for col in (5, 6, 7))


def _episode(status, start, end, source_file, **extra):
    return {"pib_raw": "ПЕРШИЙ Перший Перший", "status": status, "start_date": start, "end_date": end,
            "source_sheet": "аркуш", "source_file": source_file, **extra}


def test_open_period_takes_the_end_of_the_same_episode_only():
    """Рішення користувача ("продовження статусів"): відкритий
    період бере кінець того самого епізоду з іншої книги (закінчився пізніше
    чи того самого дня з документом), але НЕ попереднього епізоду, що
    закінчився в день його початку (переведення з лікарні до лікарні 16.10), і
    НЕ одноденного запису без документа (ЦВС ВЛК лише з датою проходження)."""
    open_bpshp = _episode("БПШП", date(2026, 10, 16), None, "book61")
    previous = _episode("БПШП", date(2026, 9, 24), date(2026, 10, 16), "cvs")
    assert amc._known_end_of_open_period(open_bpshp, [open_bpshp, previous]) is None

    open_vlk = _episode("ВЛК", date(2026, 10, 13), None, "book61")
    one_day = _episode("ВЛК", date(2026, 10, 13), date(2026, 10, 13), "cvs", end_assumed=True)
    assert amc._known_end_of_open_period(open_vlk, [open_vlk, one_day]) is None

    same_day_document = _episode("ВЛК", date(2026, 10, 13), date(2026, 10, 13), "cvs", end_assumed=False)
    later_document = _episode("ВЛК", date(2026, 10, 13), date(2026, 10, 20), "cvs", end_assumed=False)
    assert amc._known_end_of_open_period(open_vlk, [open_vlk, same_day_document]) == date(2026, 10, 13)
    assert amc._known_end_of_open_period(open_vlk, [open_vlk, later_document]) == date(2026, 10, 20)


def _table_end(ws, start):
    """Перший порожній рядок після start - кінець таблиці (нижче - текст тим,
    хто веде книгу)."""
    return next(row for row in range(start, ws.max_row + 2)
                if all(ws.cell(row=row, column=col).value is None for col in range(1, 6)))


def _names_table(ws):
    """Рядки таблиці "Невідповідності ПІБ" аркуша звіту (без назви й шапки)."""
    title_row = next(row for row in range(1, ws.max_row + 1) if ws.cell(row=row, column=1).value == "Невідповідності ПІБ")
    assert [ws.cell(row=title_row + 1, column=col).value for col in range(1, 6)] == [
        "Джерело", "Підрозділ", "ПІБ в ОБЛІК", "ПІБ у файлі", "Період у файлі",
    ]
    return [[ws.cell(row=row, column=col).value for col in range(1, 6)] for row in range(title_row + 2, _table_end(ws, title_row + 2))]


def test_a_name_spelled_differently_in_an_addon_is_matched_and_reported(tmp_path):
    """Рішення користувача (реальний випадок: в ОБЛІК "В’...", у
    book61 - без апострофа; book61-записи цієї людини раніше не звірялись
    зовсім): людину зіставлено попри апостроф (дати звіряються), а різниця
    написання - у таблиці ПІБ навіть без розбіжних дат (ПІБ файлу жовтим)."""
    oblik = _write_roster(tmp_path / "ОБЛІК.xlsx", [
        ["Посада1", "сержант", "П'ЯТИЙ П'ятий П'ятий", "ВП", "ВП", "РВЗ", "РВЗ", "РВЗ", "РВЗ", "РВЗ"],
    ], header=_WEEK_HEADER)
    records = [_period("ПЯТИЙ Пятий Пятий", "ВП", date(2026, 9, 25), date(2026, 10, 2))]

    results = amc.find_period_mismatches(Timesheet(oblik, "Табель"), records)

    assert [(r["source_file"], r["roster_pib_raw"], r["addon_pib_raw"]) for r in results] == [
        ("book61", "П'ЯТИЙ П'ятий П'ятий", "ПЯТИЙ Пятий Пятий"),
    ]
    assert all(amc._statuses_match(e, a) for a, e in results[0]["dates"].values())  # дати звіряються й збігаються
    report = str(tmp_path / "mis_match.xlsx")
    amc.write_addon_mismatch_report(results, [], report, source_files=["book61"])
    ws = load_workbook(report)["book61"]
    assert _names_table(ws) == [
        ["book61: ВП", "—", "П'ЯТИЙ П'ятий П'ятий", "ПЯТИЙ Пятий Пятий", "25.09.2026 - 02.10.2026"],
    ]
    assert ws.cell(row=3, column=4).fill.fgColor.rgb == "FFF4CCCC"


def test_vacation_without_a_destination_is_a_yellow_mismatch_in_the_tabel_month(tmp_path):
    """Рішення користувача: відпустка book61 без "Куди вибув"
    (порожньо чи "?") - розбіжність, навіть коли статуси збігаються; у
    mis_match.xlsx - дні цієї відпустки в місяці Табеля просто жовтим
    (об'єднана клітинка зі значенням Табеля, без тексту), а в "Джерело" -
    примітка. Та сама відпустка з "Куди вибув" - не розбіжність."""
    oblik = _write_roster(tmp_path / "ОБЛІК.xlsx", [
        ["Посада1", "сержант", "ПЕРШИЙ Перший Перший", "ВП", "ВП", "РВЗ", "РВЗ", "РВЗ", "РВЗ", "РВЗ"],
        ["Посада2", "матрос", "ДРУГИЙ Другий Другий", "ВП", "ВП", "РВЗ", "РВЗ", "РВЗ", "РВЗ", "РВЗ"],
    ], header=_WEEK_HEADER)
    records = [
        {**_period("ПЕРШИЙ Перший Перший", "ВП", date(2026, 9, 25), date(2026, 10, 2)), "destination_missing": True},
        {**_period("ДРУГИЙ Другий Другий", "ВП", date(2026, 9, 25), date(2026, 10, 2)), "destination_missing": False},
    ]

    results = amc.find_period_mismatches(Timesheet(oblik, "Табель"), records)

    assert [(r["roster_pib_raw"], r["no_destination"]) for r in results] == [
        ("ПЕРШИЙ Перший Перший", [date(2026, 10, 1), date(2026, 10, 2)]),
    ]
    report = str(tmp_path / "mis_match.xlsx")
    amc.write_addon_mismatch_report(results, [], report, source_files=["book61"])
    ws = load_workbook(report)["book61"]
    assert ws.cell(row=3, column=1).value == "book61: ВП; ВП: не вказано «Куди вибув»"
    merged = {str(rng) for rng in ws.merged_cells.ranges}
    assert [ws.cell(row=2, column=col).value for col in (5, 6)] == ["ВП", "ВП"]
    assert {"E2:E3", "F2:F3"} <= merged  # одна клітинка, без тексту внизу
    assert {ws.cell(row=2, column=col).fill.fgColor.rgb for col in (5, 6)} == {"FFDDEBF7"}


def test_report_pib_column_is_wide_enough_and_left_aligned(tmp_path):
    """Рішення користувача: ПІБ у mis_match.xlsx - повністю."""
    from content.report_pib_column import pib_column_width
    name = "ВІСІМНАДЦЯТИЙ Вісімнадцятий Вісімнадцятий"
    records = [{"source_file": "book61", "sources": ["book61: ВП"], "roster_pidrozdil": "Підрозділ1",
                "roster_pib_raw": name, "addon_pib_raw": name, "dates": {date(2026, 10, 1): ("РВЗ", "ВП")},
                "tabel_values": {date(2026, 10, 1): "РВЗ"}}]
    path = str(tmp_path / "mis_match.xlsx")

    amc.write_addon_mismatch_report(records, [], path, source_files=["book61"])

    ws = load_workbook(path)["book61"]
    assert ws.column_dimensions["C"].width == pib_column_width([name]) > 30
    assert ws.cell(row=2, column=3).alignment.horizontal == "left"


def test_vacation_without_a_destination_alone_is_only_a_warning():
    """Рішення користувача: у терміналі жовтим, це не помилка:
    лише відпустка без "Куди вибув", а статуси збігаються й ПІБ те саме.
    Будь-яка розбіжність статусу чи інше написання ПІБ - вже помилка."""
    base = {"roster_pib_raw": "ПЕРШИЙ Перший Перший", "addon_pib_raw": "ПЕРШИЙ Перший Перший",
            "dates": {date(2026, 10, 1): ("ВП", "ВП")}, "no_destination": [date(2026, 10, 1)]}
    assert amc.is_warning_only(base)
    assert not amc.is_warning_only({**base, "dates": {date(2026, 10, 1): ("РВЗ", "ВП")}})
    assert not amc.is_warning_only({**base, "addon_pib_raw": "ПЕРШИЙ Перший Перши"})
    assert not amc.is_warning_only({**base, "no_destination": []})


# --- БЗВП з аркуша Алф1 ------------------------------------------------------

def _without_bzvp(pib_raw, bzvp="Немає"):
    return {"pib_raw": pib_raw, "bzvp": bzvp, "source_file": "book61"}


def test_person_without_bzvp_on_duty_pay_is_a_yellow_warning(tmp_path):
    """Рішення користувача: на Алф1 у "БЗВП" немає запису, а людина в
    Табелі на 30/100/70/170 - попередження в mis_match.xlsx: ці дні жовтим
    (об'єднана клітинка зі значенням Табеля), у "Джерело" - що пише "БЗВП".
    Інші дні (10, ВП) - ні, людина без БЗВП не на цих виплатах - теж ні."""
    oblik = _write_roster(tmp_path / "ОБЛІК.xlsx", [
        ["Посада1", "матрос", "ПЕРШИЙ Перший Перший", 10, 30, 100, 70, 170, "ВП", 10],
        ["Посада2", "матрос", "ДРУГИЙ Другий Другий", 10, 10, "ППД", 10, 10, 10, 10],
        ["Посада3", "матрос", "ТРЕТІЙ Третій Третій", 100, 100, 100, 100, 100, 100, 100],
    ], header=_WEEK_HEADER)

    results = amc.find_period_mismatches(Timesheet(oblik, "Табель"), [], without_bzvp=[
        _without_bzvp("ПЕРШИЙ Перший Перший"), _without_bzvp("ДРУГИЙ Другий Другий", None),
    ])

    assert [(r["roster_pib_raw"], [d.day for d in r["no_bzvp"]], r["bzvp"]) for r in results] == [
        ("ПЕРШИЙ Перший Перший", [2, 3, 4, 5], "Немає"),
    ]
    assert amc.is_warning_only(results[0]) and not amc.only_names_differ(results[0])
    report = str(tmp_path / "mis_match.xlsx")
    amc.write_addon_mismatch_report(results, [], report, source_files=["book61"])
    ws = load_workbook(report)["book61"]
    assert ws.cell(row=2, column=1).value == "Табель (ОБЛІК.xlsx)"
    assert ws.cell(row=3, column=1).value == "book61: Алф1 - БЗВП: «Немає»"
    assert [ws.cell(row=1, column=col).value.day for col in range(5, 9)] == [2, 3, 4, 5]
    assert {ws.cell(row=2, column=col).fill.fgColor.rgb for col in range(5, 9)} == {"FFDDEBF7"}
    assert {"E2:E3", "H2:H3"} <= {str(rng) for rng in ws.merged_cells.ranges}


def test_no_bzvp_note_says_when_the_cell_is_empty_and_joins_a_real_mismatch(tmp_path):
    """Порожня "БЗВП" - "не вказано". Якщо в людини ще й розбіжність з
    іншим аркушем book61 - один рядок з обома, і це вже помилка, а не лише
    попередження (жовте має перевагу над блакитним того ж дня)."""
    oblik = _write_roster(tmp_path / "ОБЛІК.xlsx", [
        ["Посада1", "матрос", "ПЕРШИЙ Перший Перший", 100, 100, 100, 100, 100, 100, 100],
    ], header=_WEEK_HEADER)
    records = [_period("ПЕРШИЙ Перший Перший", "ВП", date(2026, 10, 1), date(2026, 10, 2))]

    results = amc.find_period_mismatches(Timesheet(oblik, "Табель"), records,
                                         without_bzvp=[_without_bzvp("ПЕРШИЙ Перший Перший", None)])

    assert len(results) == 1 and _flagged_days(results) == {1, 2} and len(results[0]["no_bzvp"]) == 7
    assert not amc.is_warning_only(results[0])
    assert amc._source_label(results[0]) == "book61: ВП; book61: Алф1 - БЗВП: не вказано"
    report = str(tmp_path / "mis_match.xlsx")
    amc.write_addon_mismatch_report(results, [], report, source_files=["book61"])
    ws = load_workbook(report)["book61"]
    assert ws.cell(row=2, column=5).fill.fgColor.rgb == "FFF4CCCC"  # 01.10 - розбіжність ВП
    assert ws.cell(row=2, column=7).fill.fgColor.rgb == "FFDDEBF7"  # 03.10 - лише без БЗВП


def test_ignore_list_hides_days_without_bzvp(tmp_path):
    """IGNORE_LISTS (BOOK_61) прибирає й ці дні; не лишилось жодного -
    людини у звіті немає."""
    oblik = _write_roster(tmp_path / "ОБЛІК.xlsx", [
        ["Посада1", "матрос", "ПЕРШИЙ Перший Перший", 100, 100, 100, 100, 100, 100, 100],
    ], header=_WEEK_HEADER)
    results = amc.find_period_mismatches(Timesheet(oblik, "Табель"), [],
                                         without_bzvp=[_without_bzvp("ПЕРШИЙ Перший Перший")])

    def ignore(end):
        return [("book61", "ПЕРШИЙ Перший Перший", date(2026, 10, 1), end)]

    partly = amc.drop_ignored_dates(results, ignore(date(2026, 10, 5)), {"book61": "book61"})
    assert [[d.day for d in r["no_bzvp"]] for r in partly] == [[6, 7]]
    assert amc.drop_ignored_dates(results, ignore(date(2026, 10, 7)), {"book61": "book61"}) == []


def test_check_warns_about_people_without_bzvp_from_the_real_book(tmp_path):
    """Наскрізно: book61 з аркушем Алф1 і колонкою "БЗВП"."""
    sheets = {name: (header, []) for name, header in ALL_SHEET_HEADERS.items()}
    sheets["Алф1"] = (["Індексація", "П.І.Б", "СТАТУС", "БЗВП"], [
        ["x1", "ПЕРШИЙ Перший Перший", "РВЗ", "Немає"],
        ["x2", "ДРУГИЙ Другий Другий", "РВЗ", "офіцер"],
    ])
    book61 = write_book61(tmp_path / "book61.xlsm", sheets)
    oblik = _write_roster(tmp_path / "ОБЛІК.xlsx", [
        ["Посада1", "матрос", "ПЕРШИЙ Перший Перший", 100, 100, 100, 100, 100, 100, 100],
        ["Посада2", "матрос", "ДРУГИЙ Другий Другий", 100, 100, 100, 100, 100, 100, 100],
    ], header=_WEEK_HEADER)

    result = check_addon_mismatches_file(oblik, [book61], report_file_name=str(tmp_path / "mis_match.xlsx"),
                                         ignore_list=())

    assert [(r["roster_pib_raw"], len(r["no_bzvp"])) for r in result.period_mismatches] == [
        ("ПЕРШИЙ Перший Перший", 7),
    ]
    assert result.report_path is not None


# --- звання з аркуша Алф1 ----------------------------------------------------

def _alf1_rank(pib_raw, rank):
    return {"pib_raw": pib_raw, "rank": rank, "source_file": "book61"}


def _ranked_roster(tmp_path, *people):
    """Табель (ПОСАДА, ЗВАННЯ, ПІБ) з людьми [(звання, ПІБ)]."""
    return Timesheet(_write_roster(tmp_path / "ОБЛІК.xlsx", [
        [f"Посада{n}", rank, pib_raw, "РВЗ", "РВЗ", "РВЗ"] for n, (rank, pib_raw) in enumerate(people, start=1)
    ]), "Табель")


def test_rank_in_oblik_is_checked_against_alf1(tmp_path):
    """Рішення користувача: ЗВАННЯ в ОБЛІК має бути таким, як "Звання" на
    Алф1. Регістр, зайві пробіли й пробіли біля дефіса не важать; з кількох
    рядків Алф1 досить одного збігу; людину, якої на Алф1 немає, не звіряємо.
    Порожнє звання в ОБЛІК - теж розбіжність."""
    timesheet = _ranked_roster(
        tmp_path,
        ("молодший сержант", "ПЕРШИЙ Перший Перший"),
        ("Штаб - сержант", "ДРУГИЙ Другий Другий"),
        ("матрос", "ТРЕТІЙ Третій Третій"),
        ("солдат", "ЧЕТВЕРТИЙ Четвертий Четвертий"),
        ("старший матрос", "П'ЯТИЙ П'ятий П'ятий"),
        (None, "ШОСТИЙ Шостий Шостий"),
    )
    ranks = [
        _alf1_rank("ПЕРШИЙ Перший Перший", "сержант"),
        _alf1_rank("ДРУГИЙ Другий Другий", "штаб-сержант"),
        _alf1_rank("ТРЕТІЙ  Третій Третій", " Матрос "),
        _alf1_rank("П'ЯТИЙ П'ятий П'ятий", "матрос"),
        _alf1_rank("П'ЯТИЙ П'ятий П'ятий", "старший матрос"),
        _alf1_rank("ШОСТИЙ Шостий Шостий", "матрос"),
        _alf1_rank("СЬОМИЙ Сьомий Сьомий", "сержант"),
    ]

    mismatches = amc.find_rank_mismatches(timesheet, ranks)

    assert [(m["roster_pib_raw"], m["roster_rank"], m["addon_rank"], m["source_file"]) for m in mismatches] == [
        ("ПЕРШИЙ Перший Перший", "молодший сержант", "сержант", "book61"),
        ("ШОСТИЙ Шостий Шостий", None, "матрос", "book61"),
    ]


def test_tabel_without_a_rank_column_is_not_checked(tmp_path):
    oblik = _write_roster(tmp_path / "ОБЛІК.xlsx", [["Посада1", "ПЕРШИЙ Перший Перший", "РВЗ", "РВЗ", "РВЗ"]],
                          header=["ПОСАДА", "ПІБ", *_HEADER[3:]])

    assert amc.find_rank_mismatches(Timesheet(oblik, "Табель"), [_alf1_rank("ПЕРШИЙ Перший Перший", "сержант")]) == []


def _rank_rows(ws, title_row):
    """Рядки таблиці звань чи посад (з назвою й шапкою) - до наступної."""
    return [[ws.cell(row=row, column=col).value for col in range(1, 6)]
            for row in range(title_row, _table_end(ws, title_row))]


def test_rank_mismatches_are_a_table_on_the_book_sheet(tmp_path):
    """mis_match.xlsx: "Невідповідності звання" на аркуші book61 - звання в
    ОБЛІК без заливки, на Алф1 жовтим. Лише звання - таблиця з першого рядка,
    без напису "Розбіжностей немає"; з розбіжностями за датами - під ними."""
    mismatches = amc.find_rank_mismatches(
        _ranked_roster(tmp_path, ("молодший сержант", "ПЕРШИЙ Перший Перший")),
        [_alf1_rank("ПЕРШИЙ Перший Перший", "сержант")],
    )
    only_ranks = str(tmp_path / "only_ranks.xlsx")

    assert amc.write_addon_mismatch_report([], [], only_ranks, source_files=["book61"],
                                           rank_mismatches=mismatches) == only_ranks
    ws = load_workbook(only_ranks)["book61"]
    assert _rank_rows(ws, 1) == [
        ["Невідповідності звання", None, None, None, None],
        ["Джерело", "Підрозділ", "ПІБ", "Звання в ОБЛІК", "Звання у файлі"],
        ["book61: Алф1", "—", "ПЕРШИЙ Перший Перший", "молодший сержант", "сержант"],
    ]
    assert (ws.cell(row=3, column=4).fill.fgColor.rgb, ws.cell(row=3, column=5).fill.fgColor.rgb) == (
        "00000000", "FFF4CCCC")

    with_dates = str(tmp_path / "with_dates.xlsx")
    period = {"source_file": "book61", "sources": ["book61: ВП"], "roster_pidrozdil": None,
              "roster_pib_raw": "ДРУГИЙ Другий Другий", "addon_pib_raw": "ДРУГИЙ Другий Другий",
              "dates": {date(2026, 7, 1): ("РВЗ", "ВП")}}
    amc.write_addon_mismatch_report([period], [], with_dates, source_files=["book61"], rank_mismatches=mismatches)
    ws = load_workbook(with_dates)["book61"]
    assert ws.cell(row=2, column=3).value == "ДРУГИЙ Другий Другий"
    assert _rank_rows(ws, 5)[0][0] == "Невідповідності звання" and ws.cell(row=7, column=5).value == "сержант"


def test_check_compares_ranks_with_the_real_book(tmp_path):
    """Наскрізно: book61 з аркушем Алф1 і колонкою "Звання"."""
    sheets = {name: (header, []) for name, header in ALL_SHEET_HEADERS.items()}
    sheets["Алф1"] = (["Індексація", "Звання", "П.І.Б"], [
        ["x1", "сержант", "ПЕРШИЙ Перший Перший"],
        ["x2", "матрос", "ДРУГИЙ Другий Другий"],
    ])
    book61 = write_book61(tmp_path / "book61.xlsm", sheets)
    oblik = _write_roster(tmp_path / "ОБЛІК.xlsx", [
        ["Посада1", "молодший сержант", "ПЕРШИЙ Перший Перший", "РВЗ", "РВЗ", "РВЗ"],
        ["Посада2", "матрос", "ДРУГИЙ Другий Другий", "РВЗ", "РВЗ", "РВЗ"],
    ])

    result = check_addon_mismatches_file(oblik, [book61], report_file_name=str(tmp_path / "mis_match.xlsx"),
                                         ignore_list=())

    assert result.period_mismatches == []
    assert [(m["roster_pib_raw"], m["addon_rank"]) for m in result.rank_mismatches] == [("ПЕРШИЙ Перший Перший", "сержант")]
    assert result.report_path is not None


def _alf1_position(pib_raw, position):
    return {"pib_raw": pib_raw, "position": position, "source_file": "book61"}


def _positioned_roster(tmp_path, *people):
    """Табель (ПОСАДА, ЗВАННЯ, ПІБ) з людьми [(посада, ПІБ)]."""
    return Timesheet(_write_roster(tmp_path / "ОБЛІК.xlsx", [
        [position, "матрос", pib_raw, "РВЗ", "РВЗ", "РВЗ"] for position, pib_raw in people
    ]), "Табель")


def test_position_in_oblik_is_checked_against_alf1(tmp_path):
    """Рішення користувача: ПОСАДА в ОБЛІК має бути такою, як "Посада" на
    Алф1 - за тими самими правилами, що й звання: регістр, зайві пробіли й
    пробіли біля дефіса не важать; з кількох рядків Алф1 досить одного збігу;
    людину, якої на Алф1 немає, не звіряємо. Порожня посада на Алф1 проти
    посади в ОБЛІК - теж невідповідність (рядків "не прийняв посаду" тут уже
    немає - їх не дає read_alf1_positions)."""
    timesheet = _positioned_roster(
        tmp_path,
        ("Заступник командира бойової машини-навідник-оператор", "ПЕРШИЙ Перший Перший"),
        ("Командир бойової машини - командир  відділення", "ДРУГИЙ Другий Другий"),
        ("Стрілець", "ТРЕТІЙ Третій Третій"),
        ("Водій", "ЧЕТВЕРТИЙ Четвертий Четвертий"),
        ("Стрілець", "П'ЯТИЙ П'ятий П'ятий"),
    )
    positions = [
        _alf1_position("ПЕРШИЙ Перший Перший", "Командир бойової машини-командир відділення"),
        _alf1_position("ДРУГИЙ Другий Другий", "командир бойової машини-командир відділення"),
        _alf1_position("ТРЕТІЙ Третій Третій", None),
        _alf1_position("П'ЯТИЙ П'ятий П'ятий", "Гранатометник"),
        _alf1_position("П'ЯТИЙ П'ятий П'ятий", "Стрілець"),
        _alf1_position("ШОСТИЙ Шостий Шостий", "Водій"),
    ]

    mismatches = amc.find_position_mismatches(timesheet, positions)

    assert [(m["roster_pib_raw"], m["roster_position"], m["addon_position"]) for m in mismatches] == [
        ("ПЕРШИЙ Перший Перший", "Заступник командира бойової машини-навідник-оператор",
         "Командир бойової машини-командир відділення"),
        ("ТРЕТІЙ Третій Третій", "Стрілець", None),
    ]


def test_rank_and_position_mismatches_are_tables_on_the_book_sheet(tmp_path):
    """mis_match.xlsx, аркуш book61: "Невідповідності звання", під нею
    "Невідповідності посади" - посада в ОБЛІК без заливки, на Алф1 жовтим;
    довга посада переноситься (рядок вищий), порожня - "—"."""
    timesheet = _positioned_roster(tmp_path, ("Заступник командира бойової машини-навідник-оператор",
                                              "ПЕРШИЙ Перший Перший"), ("Стрілець", "ДРУГИЙ Другий Другий"))
    ranks = amc.find_rank_mismatches(timesheet, [_alf1_rank("ПЕРШИЙ Перший Перший", "сержант")])
    positions = amc.find_position_mismatches(timesheet, [
        _alf1_position("ПЕРШИЙ Перший Перший", "Командир бойової машини-командир відділення"),
        _alf1_position("ДРУГИЙ Другий Другий", None),
    ])
    path = str(tmp_path / "mis_match.xlsx")

    assert amc.write_addon_mismatch_report([], [], path, source_files=["book61"], rank_mismatches=ranks,
                                           position_mismatches=positions) == path

    ws = load_workbook(path)["book61"]
    assert _rank_rows(ws, 1)[:2] == [
        ["Невідповідності звання", None, None, None, None],
        ["Джерело", "Підрозділ", "ПІБ", "Звання в ОБЛІК", "Звання у файлі"],
    ]
    assert _rank_rows(ws, 5) == [
        ["Невідповідності посади", None, None, None, None],
        ["Джерело", "Підрозділ", "ПІБ", "Посада в ОБЛІК", "Посада у файлі"],
        ["book61: Алф1", "—", "ПЕРШИЙ Перший Перший", "Заступник командира бойової машини-навідник-оператор",
         "Командир бойової машини-командир відділення"],
        ["book61: Алф1", "—", "ДРУГИЙ Другий Другий", "Стрілець", "—"],
    ]
    assert (ws.cell(row=7, column=4).fill.fgColor.rgb, ws.cell(row=7, column=5).fill.fgColor.rgb) == (
        "00000000", "FFF4CCCC")
    assert ws.cell(row=7, column=4).alignment.wrap_text and ws.row_dimensions[7].height > 20
    assert ws.row_dimensions[8].height == 20

    only_positions = str(tmp_path / "only_positions.xlsx")
    amc.write_addon_mismatch_report([], [], only_positions, source_files=["book61"], position_mismatches=positions)
    assert load_workbook(only_positions)["book61"].cell(row=1, column=1).value == "Невідповідності посади"


def test_check_compares_positions_with_the_real_book(tmp_path):
    """Наскрізно: book61 з аркушем Алф1 і колонками "Повна посада" й "Посада".
    Реальний випадок: четверо людей на Алф1 - "Не прийняв посаду" (колонка
    "Підрозділ", посада порожня), а в ОБЛІК з посадою; рішення користувача -
    таких у звірку посад не брати."""
    sheets = {name: (header, []) for name, header in ALL_SHEET_HEADERS.items()}
    sheets["Алф1"] = (["Індексація", "Звання", "П.І.Б", "Підрозділ", "Повна посада", "Посада"], [
        ["x1", "матрос", "ПЕРШИЙ Перший Перший", "1 рота", "Стрілець 1 відділення", "Стрілець"],
        ["x2", "матрос", "ДРУГИЙ Другий Другий", "1 рота", "Водій 1 взводу", "Водій"],
        ["x3", "матрос", "ТРЕТІЙ Третій Третій", "Не прийняв посаду", None, None],
    ])
    book61 = write_book61(tmp_path / "book61.xlsm", sheets)
    oblik = _write_roster(tmp_path / "ОБЛІК.xlsx", [
        ["Стрілець", "матрос", "ПЕРШИЙ Перший Перший", "РВЗ", "РВЗ", "РВЗ"],
        ["Стрілець", "матрос", "ДРУГИЙ Другий Другий", "РВЗ", "РВЗ", "РВЗ"],
        ["Стрілець", "матрос", "ТРЕТІЙ Третій Третій", "РВЗ", "РВЗ", "РВЗ"],
    ])

    result = check_addon_mismatches_file(oblik, [book61], report_file_name=str(tmp_path / "mis_match.xlsx"),
                                         ignore_list=())

    assert result.rank_mismatches == ()
    assert [(m["roster_pib_raw"], m["addon_position"]) for m in result.position_mismatches] == [
        ("ДРУГИЙ Другий Другий", "Водій"),
    ]
    assert result.report_path is not None
    # Галочку book61 знято - і її таблиць на Алф1 немає.
    unticked = check_addon_mismatches_file(oblik, [book61], report_file_name=str(tmp_path / "mis_match.xlsx"),
                                           ignore_list=(), kinds=("cvs",))
    assert (unticked.position_mismatches, unticked.report_path, unticked.checked_files) == ((), None, [])
    assert unticked.unticked_books == ("book61",) and unticked.missing_books == ("ЦВС",)


def test_a_name_spelled_differently_is_reported_even_without_dates_in_the_tabel(tmp_path):
    """Запис книги цілком поза датами Табеля (лише вересень) - дат звіряти
    нема, але інше написання ПІБ однаково показується."""
    oblik = _write_roster(tmp_path / "ОБЛІК.xlsx", [
        ["Посада1", "сержант", "П'ЯТИЙ П'ятий П'ятий", "РВЗ", "РВЗ", "РВЗ", "РВЗ", "РВЗ", "РВЗ", "РВЗ"],
    ], header=_WEEK_HEADER)
    records = [_period("ПЯТИЙ Пятий Пятий", "ВП", date(2026, 9, 1), date(2026, 9, 5))]

    results = amc.find_period_mismatches(Timesheet(oblik, "Табель"), records)

    assert [(r["addon_pib_raw"], r["sources"], r["dates"]) for r in results] == [("ПЯТИЙ Пятий Пятий", ["book61: ВП"], {})]


def test_a_day_without_a_document_does_not_end_an_open_treatment(tmp_path):
    """Реальний випадок: БПШП з 01.10 без виписки, ЦВС - ВЛК 05.10 лише з
    датою проходження (end_assumed). Лікування після ВЛК триває, а не
    лишається без жодного запису ("немає запису на аркуші ШП")."""
    oblik = _write_roster(tmp_path / "ОБЛІК.xlsx", [
        ["Посада1", "матрос", "ПЕРШИЙ Перший Перший", "БПШП", "БПШП", "БПШП", "БПШП", "ВЛК", "БПШП", "БПШП"],
    ], header=_WEEK_HEADER)
    records = [
        _period("ПЕРШИЙ Перший Перший", "БПШП", date(2026, 10, 1), None, "СОМАТИКА-ПОРАНЕНІ", "cvs"),
        {**_period("ПЕРШИЙ Перший Перший", "ВЛК", date(2026, 10, 5), date(2026, 10, 5), "ВЛК", "cvs"), "end_assumed": True},
    ]

    assert amc.find_period_mismatches(Timesheet(oblik, "Табель"), records,
                                      files_by_kind={"book61": "book61", "cvs": "cvs"}) == []


def test_returned_from_szch_accepts_any_status_of_someone_back_on_duty():
    """Рішення користувача: "Повер" (book61, повернувся з СЗЧ) - збіг з
    будь-яким статусом Табеля, крім ADDON_NOT_RETURNED_AFTER_SZCH_STATUSES
    (і їхніх форм для виплат, напр. "100_БПШП")."""
    from constants import ADDON_NOT_RETURNED_AFTER_SZCH_STATUSES

    for actual in ("РВЗ", 100, 30, "ВП", "ШП", "Повер"):
        assert amc._statuses_match("Повер", actual), actual
    for actual in (*ADDON_NOT_RETURNED_AFTER_SZCH_STATUSES, *amc._payment_converted_forms("БЗ")):
        assert not amc._statuses_match("Повер", actual), actual


def test_a_misspelled_name_in_a_book_is_matched_and_shown_as_a_spelling_difference(tmp_path):
    """Реальний випадок: у Табелі ім'я з опискою, у book61 - інакше (прізвище
    й по батькові ті самі). Записи книги приєднуються до людини Табеля, дати
    звіряються як звичайно, а звіт показує обидва написання ПІБ. Інше ім'я
    (не описка) і людина, яку книга вже знає під табельним ПІБ, - ні."""
    oblik = _write_roster(tmp_path / "ОБЛІК.xlsx", [
        ["Посада1", "матрос", "ДРУГИЙ Другий Другий", "СЗЧ", "СЗЧ", "СЗЧ", "СЗЧ", "СЗЧ", "СЗЧ", "СЗЧ"],
        ["Посада2", "матрос", "ТРЕТІЙ Третій Третій", "РВЗ", "РВЗ", "РВЗ", "РВЗ", "РВЗ", "РВЗ", "РВЗ"],
        ["Посада3", "матрос", "ЧЕТВЕРТИЙ Четвертий Четвертий", "РВЗ", "РВЗ", "РВЗ", "РВЗ", "РВЗ", "РВЗ", "РВЗ"],
    ], header=_WEEK_HEADER)
    records = [
        _period("ДРУГИЙ Дугий Другий", "СЗЧ", date(2026, 10, 1), None, "СЗЧ"),
        _period("ТРЕТІЙ Сьомий Третій", "СЗЧ", date(2026, 10, 1), None, "СЗЧ"),  # інша людина
        _period("ЧЕТВЕРТИЙ Четвертий Четвертий", "ВП", date(2026, 9, 1), date(2026, 9, 5)),
        _period("ЧЕТВЕРТИЙ Четвртий Четвертий", "СЗЧ", date(2026, 10, 1), None, "СЗЧ"),
    ]

    results = amc.find_period_mismatches(Timesheet(oblik, "Табель"), records)

    assert [(r["roster_pib_raw"], r["addon_pib_raw"], r["dates"]) for r in results] == [
        ("ДРУГИЙ Другий Другий", "ДРУГИЙ Дугий Другий", {
            date(2026, 10, day): ("СЗЧ", "СЗЧ") for day in range(1, 8)
        }),
    ]


def _trip(pib_raw, start, planned_end):
    """Рядок аркуша "ВД" без фактичного кінця (content/addon_reader.py)."""
    return {**_period(pib_raw, "ВД", start, None, "ВД"), "planned_end": planned_end, "arrival_date": planned_end}


def test_open_trip_is_confirmed_only_until_its_planned_end(tmp_path):
    """Реальний випадок: у book61 ВД з "Дата кінця" 04.10 без дати прибуття,
    далі жодного запису, а в Табелі й далі ВД. Дні після плану мають бути
    розбіжністю, а не збігом з відкритим періодом."""
    oblik = _write_roster(tmp_path / "ОБЛІК.xlsx", [
        ["Посада1", "матрос", "ПЕРШИЙ Перший Перший", "ВД", "ВД", "ВД", "ВД", "ВД", "ВД", "ВД"],
    ], header=_WEEK_HEADER)
    records = [_trip("ПЕРШИЙ Перший Перший", date(2026, 9, 14), date(2026, 10, 4))]

    results = amc.find_period_mismatches(Timesheet(oblik, "Табель"), records, files_by_kind={"book61": "book61"})

    no_record = "немає запису на аркуші ВД"
    assert [(r["source_file"], r["sources"], r["dates"]) for r in results] == [("book61", ["book61: ВД"], {
        **{date(2026, 10, day): ("ВД", "ВД") for day in range(1, 5)},
        **{date(2026, 10, day): ("ВД", no_record) for day in range(5, 8)},
    })]


def test_trip_extended_on_the_next_row_has_no_gap(tmp_path):
    """Реальний випадок: "продовжено" - наступний рядок ВД іде впритул, і
    розбіжності немає."""
    oblik = _write_roster(tmp_path / "ОБЛІК.xlsx", [
        ["Посада1", "матрос", "ПЕРШИЙ Перший Перший", "ВД", "ВД", "ВД", "ВД", "ВД", "ВД", "ВД"],
    ], header=_WEEK_HEADER)
    records = [
        _trip("ПЕРШИЙ Перший Перший", date(2026, 9, 14), date(2026, 10, 3)),
        _trip("ПЕРШИЙ Перший Перший", date(2026, 10, 4), date(2026, 10, 20)),
    ]

    assert amc.find_period_mismatches(Timesheet(oblik, "Табель"), records, files_by_kind={"book61": "book61"}) == []


def test_return_at_the_planned_end_is_not_a_mismatch(tmp_path):
    """Дати прибуття в книзі немає, а "Дата кінця" здебільшого і є цим днем: РВЗ
    у Табелі того дня - не розбіжність, як і в будь-який день прибуття. Далі
    людина на службі, запис книги не потрібен."""
    oblik = _write_roster(tmp_path / "ОБЛІК.xlsx", [
        ["Посада1", "матрос", "ПЕРШИЙ Перший Перший", "ВД", "ВД", 30, 100, 100, 100, 100],
    ], header=_WEEK_HEADER)
    records = [_trip("ПЕРШИЙ Перший Перший", date(2026, 9, 14), date(2026, 10, 3))]

    assert amc.find_period_mismatches(Timesheet(oblik, "Табель"), records, files_by_kind={"book61": "book61"}) == []


def test_planned_end_does_not_bring_a_trip_back_after_a_later_event():
    """План не закриває запис: як і кожен відкритий період, він закінчується
    перед пізнішою подією й після неї не продовжується (лікування посеред
    відрядження без дати прибуття)."""
    trip = _trip("ПЕРШИЙ Перший Перший", date(2026, 10, 1), date(2026, 10, 7))
    treatment = _period("ПЕРШИЙ Перший Перший", "ШП", date(2026, 10, 3), date(2026, 10, 4), "ШП")
    date_columns = [(day, date(2026, 10, day)) for day in range(1, 8)]

    timeline = amc._paint_timeline([trip, treatment], date_columns, date(2026, 10, 7))

    assert {day.day: record["status"] for day, record in timeline.items()} == {1: "ВД", 2: "ВД", 3: "ШП", 4: "ШП"}


@pytest.mark.parametrize("status, source_file, sheet", [
    ("ВД", "book61", "ВД"),
    ("ППД", "book61", "ППД"),
    ("БЗВП", "journal", "БЗВП"),
    ("Адап", "journal", "Адаптація"),
])
def test_number_without_a_book_record_is_reported_by_the_status_behind_it(tmp_path, status, source_file, sheet):
    """Реальні випадки: у ОБЛІК для виплат усі ці статуси - число 10, і людину
    у ВД чи ППД без жодного запису звірка не бачила. Шукаємо запис за статусом
    за числом і показуємо цей статус, бо 10 - лише вид оплати."""
    oblik = _write_roster(tmp_path / "ОБЛІК.xlsx", [
        ["Посада1", "матрос", "ПЕРШИЙ Перший Перший", 10, 10, "РВЗ", "РВЗ", "РВЗ", "РВЗ", "РВЗ"],
    ], header=_WEEK_HEADER)
    timesheet = Timesheet(oblik, "Табель")
    timesheet.statuses_behind_numbers = {(2, date(2026, 10, day)): status for day in (1, 2)}

    results = amc.find_period_mismatches(timesheet, [], files_by_kind={"book61": "book61", "journal": "journal"})

    no_record = f"немає запису на аркуші {sheet}"
    assert [(r["source_file"], r["sources"], r["dates"]) for r in results] == [(source_file, [f"{source_file}: {sheet}"], {
        date(2026, 10, 1): (status, no_record),
        date(2026, 10, 2): (status, no_record),
    })]


@pytest.mark.parametrize("cell, behind", [("НОВ", None), (10, "НОВ")])
def test_new_arrival_is_not_looked_up_in_the_books(tmp_path, cell, behind):
    """Рішення користувача: НОВ - людина ще без БЗВП чи Адаптації, тож запису в
    журналі в неї й не має бути. Реальний випадок: у Табелі НОВ до 21.10,
    у журналі Адаптація з 22.10, а звіт писав "немає запису на аркуші
    Адаптація" за дні до неї."""
    oblik = _write_roster(tmp_path / "ОБЛІК.xlsx", [
        ["Посада1", "матрос", "ПЕРШИЙ Перший Перший", cell, cell, "Адап", "Адап", "Адап", "Адап", "Адап"],
    ], header=_WEEK_HEADER)
    timesheet = Timesheet(oblik, "Табель")
    if behind:
        timesheet.statuses_behind_numbers = {(2, date(2026, 10, day)): behind for day in (1, 2)}
    records = [_period("ПЕРШИЙ Перший Перший", "Адап", date(2026, 10, 3), date(2026, 10, 9), "Адаптація", "journal")]

    assert amc.find_period_mismatches(timesheet, records, files_by_kind={"book61": "book61", "journal": "journal"}) == []


def test_new_arrival_is_still_compared_with_a_record_of_that_day(tmp_path):
    """Шукати запис не треба, але запис книги на цей день звіряється, як завжди."""
    oblik = _write_roster(tmp_path / "ОБЛІК.xlsx", [
        ["Посада1", "матрос", "ПЕРШИЙ Перший Перший", "НОВ", "НОВ", "РВЗ", "РВЗ", "РВЗ", "РВЗ", "РВЗ"],
    ], header=_WEEK_HEADER)
    records = [_period("ПЕРШИЙ Перший Перший", "ШП", date(2026, 10, 1), date(2026, 10, 2), "ШП")]

    results = amc.find_period_mismatches(Timesheet(oblik, "Табель"), records, files_by_kind={"book61": "book61"})

    assert [r["dates"] for r in results] == [{date(2026, 10, 1): ("НОВ", "ШП"), date(2026, 10, 2): ("НОВ", "ШП")}]


def test_number_covered_by_a_book_record_needs_nothing_more(tmp_path):
    oblik = _write_roster(tmp_path / "ОБЛІК.xlsx", [
        ["Посада1", "матрос", "ПЕРШИЙ Перший Перший", 10, 10, 10, 10, 10, 10, 10],
    ], header=_WEEK_HEADER)
    timesheet = Timesheet(oblik, "Табель")
    timesheet.statuses_behind_numbers = {(2, date(2026, 10, day)): "ППД" for day in range(1, 8)}
    records = [_period("ПЕРШИЙ Перший Перший", "ППД", date(2026, 9, 1), None, "ППД")]

    assert amc.find_period_mismatches(timesheet, records, files_by_kind={"book61": "book61"}) == []


def test_number_with_no_status_behind_it_needs_no_record(tmp_path):
    """Вид оплати людини на службі (100/30/70/170): статусу за ним немає, і
    жодна книга не мусить такого дня щось казати."""
    oblik = _write_roster(tmp_path / "ОБЛІК.xlsx", [
        ["Посада1", "матрос", "ПЕРШИЙ Перший Перший", 100, 30, 70, 170, 100, 30, 70],
    ], header=_WEEK_HEADER)

    assert amc.find_period_mismatches(Timesheet(oblik, "Табель"), [],
                                      files_by_kind={"book61": "book61", "journal": "journal"}) == []


_EVENING_DAY = date(2026, 10, 3)


def _roster_with_evening_arrival(tmp_path, day_value, behind=None):
    """ВЛК, ВЛК, день прибуття "після 17.00" (day_value), далі РВЗ."""
    oblik = _write_roster(tmp_path / "ОБЛІК.xlsx", [
        ["Посада1", "матрос", "ПЕРШИЙ Перший Перший", "ВЛК", "ВЛК", day_value, "РВЗ", "РВЗ", "РВЗ", "РВЗ"],
    ], header=_WEEK_HEADER)
    timesheet = Timesheet(oblik, "Табель")
    timesheet.after_hours_arrivals = {(2, _EVENING_DAY)}
    if behind:
        timesheet.statuses_behind_numbers = {(2, _EVENING_DAY): behind}
    return timesheet


@pytest.mark.parametrize("day_value, behind", [("ППД", None), (10, "ППД")])
def test_ppd_on_an_evening_arrival_day_needs_no_book_record(tmp_path, day_value, behind):
    """Реальний випадок: ВЛК у book61 закінчилась напередодні, людина прибула
    "після 17.00", і ППД цього дня дає сам рапорт (рішення користувача). На
    аркуші ППД такого запису не буває, тож і розбіжності немає."""
    timesheet = _roster_with_evening_arrival(tmp_path, day_value, behind)
    records = [_period("ПЕРШИЙ Перший Перший", "ВЛК", date(2026, 9, 20), date(2026, 10, 2), "ВЛК")]

    assert amc.find_period_mismatches(timesheet, records, files_by_kind={"book61": "book61"}) == []


@pytest.mark.parametrize("day_value, behind", [("ППД", None), (10, "ППД")])
def test_book_period_ending_on_an_evening_arrival_day_agrees_with_ppd(tmp_path, day_value, behind):
    """Реальний випадок: той самий запис рапорту, але ВЛК у book61 до дня
    прибуття включно. Книга тут теж права: день той самий, різниця лише в
    правилі "після 17.00"."""
    timesheet = _roster_with_evening_arrival(tmp_path, day_value, behind)
    records = [{
        **_period("ПЕРШИЙ Перший Перший", "ВЛК", date(2026, 9, 20), _EVENING_DAY, "ВЛК"),
        "arrival_date": _EVENING_DAY,
    }]

    assert amc.find_period_mismatches(timesheet, records, files_by_kind={"book61": "book61"}) == []


def test_ppd_without_an_evening_arrival_still_needs_a_book_record(tmp_path):
    timesheet = _roster_with_evening_arrival(tmp_path, "ППД")
    timesheet.after_hours_arrivals = set()

    results = amc.find_period_mismatches(timesheet, [], files_by_kind={"book61": "book61"})

    assert [r["dates"][_EVENING_DAY] for r in results] == [("ППД", "немає запису на аркуші ППД")]


def test_evening_arrival_excuses_only_ppd_of_that_day(tmp_path):
    """Вписане вручну звіряється, як завжди, і наступні дні теж: книга, де
    людина далі на ВЛК, суперечить рапорту."""
    timesheet = _roster_with_evening_arrival(tmp_path, "ШП")
    records = [_period("ПЕРШИЙ Перший Перший", "ВЛК", date(2026, 9, 20), date(2026, 10, 4), "ВЛК")]

    results = amc.find_period_mismatches(timesheet, records, files_by_kind={"book61": "book61"})

    wrong_days = [day for day, (actual, expected) in results[0]["dates"].items() if not amc._statuses_match(expected, actual)]
    assert wrong_days == [_EVENING_DAY, date(2026, 10, 4)]


# --- журнал лікування ---------------------------------------------------------

_PERSON = "ПЕРШИЙ Перший Перший"
_JOURNAL = "журнал"
_WITH_JOURNAL = {ADDON_TREATMENT_JOURNAL_KIND: _JOURNAL}
_NO_TREATMENT_RECORD = "немає запису в журналі лікування"


def _treatment(start, end, pib_raw=_PERSON):
    return {
        **_period(pib_raw, ADDON_TREATMENT_JOURNAL_STATUS, start, end, "2026", _JOURNAL),
        "arrival_date": end, "end_before_start": False,
    }


def _week(tmp_path, *days):
    """Табель ПЕРШОГО на 01-07.10: days, далі РВЗ."""
    cells = [*days, *["РВЗ"] * (7 - len(days))]
    oblik = _write_roster(tmp_path / "ОБЛІК.xlsx", [["Посада1", "матрос", _PERSON, *cells]], header=_WEEK_HEADER)
    return Timesheet(oblik, "Табель")


def _october(day):
    return date(2026, 10, day)


@pytest.mark.parametrize("value", ["ШП", "БПШП", "ЛМР", "ЗВФН", "100_БПШП", "10_МЕД"])
def test_treatment_statuses_agree_with_the_journal(tmp_path, value):
    """Статусу в журналі немає, тож підходить будь-який з чотирьох статусів чи
    його форма в ОБЛІК для виплат."""
    results = amc.find_period_mismatches(
        _week(tmp_path, value, value, value), [_treatment(_october(1), _october(3))], files_by_kind=_WITH_JOURNAL,
    )

    assert results == []


@pytest.mark.parametrize("status", ["ШП", "БПШП", "ЛМР", "ЗВФН"])
def test_treatment_day_without_a_journal_record_is_reported(tmp_path, status):
    """Рішення користувача: людина зі статусом лікування має бути в журналі."""
    results = amc.find_period_mismatches(_week(tmp_path, status, status), [], files_by_kind=_WITH_JOURNAL)

    assert [(r["source_file"], r["sources"], r["dates"]) for r in results] == [(_JOURNAL, ["журнал лікування"], {
        _october(1): (status, _NO_TREATMENT_RECORD),
        _october(2): (status, _NO_TREATMENT_RECORD),
    })]


@pytest.mark.parametrize("behind, reported", [("ШП", True), ("ЛМР", True), ("ВЛК", False)])
def test_payment_category_is_looked_up_by_the_status_behind_it(tmp_path, behind, reported):
    """10_МЕД - це і ШП, і ЛМР, і ВЛК, а ВЛК журнал лікування не веде. У
    розбіжності показується статус."""
    timesheet = _week(tmp_path, "10_МЕД")
    timesheet.statuses_behind_categories = {(2, _october(1)): behind}

    results = amc.find_period_mismatches(timesheet, [], files_by_kind=_WITH_JOURNAL)

    assert [r["dates"] for r in results] == ([{_october(1): (behind, _NO_TREATMENT_RECORD)}] if reported else [])


def test_category_on_a_file_without_reports_is_shown_as_is(tmp_path):
    """Без рапортів статусу за категорією немає, а сама вона належить до форм ШП."""
    results = amc.find_period_mismatches(_week(tmp_path, "10_МЕД"), [], files_by_kind=_WITH_JOURNAL)

    assert [r["dates"] for r in results] == [{_october(1): ("10_МЕД", _NO_TREATMENT_RECORD)}]


def test_status_behind_a_category_is_not_used_for_a_plain_status(tmp_path):
    """Файл стройової: у клітинці сам статус ШП, хоч у виплатах за нього БПШП."""
    timesheet = _week(tmp_path, "ШП")
    timesheet.statuses_behind_categories = {(2, _october(1)): "БПШП"}

    results = amc.find_period_mismatches(timesheet, [], files_by_kind=_WITH_JOURNAL)

    assert [r["dates"] for r in results] == [{_october(1): ("ШП", _NO_TREATMENT_RECORD)}]


def test_journal_day_with_another_status_is_a_mismatch(tmp_path):
    """Журнал каже, що людина лікується, а в Табелі вона на службі."""
    results = amc.find_period_mismatches(
        _week(tmp_path, "ШП", "РВЗ", "ШП"), [_treatment(_october(1), _october(3))], files_by_kind=_WITH_JOURNAL,
    )

    assert [r["dates"][_october(2)] for r in results] == [("РВЗ", ADDON_TREATMENT_JOURNAL_STATUS)]


@pytest.mark.parametrize("next_status", ["РВЗ", 30, "ППД", "СЗЧ", "Смерть"])
def test_any_status_fits_the_discharge_day(tmp_path, next_status):
    """Реальні випадки: у день виписки людина вже в РВЗ, у ППД чи в СЗЧ."""
    results = amc.find_period_mismatches(
        _week(tmp_path, "ШП", next_status), [_treatment(_october(1), _october(2))], files_by_kind=_WITH_JOURNAL,
    )

    assert results == []


def test_open_treatment_without_later_events_expects_treatment_to_the_end(tmp_path):
    results = amc.find_period_mismatches(
        _week(tmp_path, "ШП", "ШП"), [_treatment(_october(1), None)], files_by_kind=_WITH_JOURNAL,
    )

    wrong_days = [day.day for day, (actual, expected) in results[0]["dates"].items()
                  if not amc._statuses_match(expected, actual)]
    assert wrong_days == [3, 4, 5, 6, 7]


def test_open_treatment_ends_before_a_later_event_of_any_book(tmp_path):
    """Виписку в журналі часто не заповнюють: пізніша відпустка в book61 каже,
    що лікування вже скінчилось."""
    records = [_treatment(_october(1), None), _period(_PERSON, "ВП", _october(3), _october(7))]

    assert amc.find_period_mismatches(
        _week(tmp_path, "ШП", "ШП", "ВП", "ВП", "ВП", "ВП", "ВП"), records, files_by_kind=_WITH_JOURNAL,
    ) == []


def test_open_treatment_ends_with_the_discharge_known_to_another_book(tmp_path):
    records = [_treatment(_october(1), None), _period(_PERSON, "ШП", _october(1), _october(2), "ШП")]

    assert amc.find_period_mismatches(_week(tmp_path, "ШП", "ШП"), records, files_by_kind=_WITH_JOURNAL) == []


def test_open_treatment_confirms_the_next_hospital_of_the_same_chain(tmp_path):
    """Реальний випадок: людину перевели до іншої лікарні, у book61 новий
    рядок, а в журналі той самий без виписки. Це лікування, а не "немає
    запису"."""
    records = [
        _treatment(_october(1), None),
        _period(_PERSON, "ШП", _october(1), _october(3), "ШП"),
        _period(_PERSON, "ШП", _october(4), None, "ШП"),
    ]

    assert amc.find_period_mismatches(_week(tmp_path, *["ШП"] * 7), records, files_by_kind=_WITH_JOURNAL) == []


def test_treatment_with_a_year_typo_covers_nothing(tmp_path):
    """Реальний випадок: виписка 20.10.2025 при госпіталізації 15.10.2026. Дні
    показуються як "немає запису", а саму дату друкує список підозрілих."""
    record = {**_treatment(_october(1), date(2025, 10, 5)), "end_before_start": True}

    results = amc.find_period_mismatches(_week(tmp_path, "ШП"), [record], files_by_kind=_WITH_JOURNAL)

    assert [r["dates"] for r in results] == [{_october(1): ("ШП", _NO_TREATMENT_RECORD)}]


def test_journal_does_not_hide_a_mismatch_of_a_more_precise_book(tmp_path):
    """book61 каже ВЛК, у Табелі ШП: "будь-який статус лікування" журналу не
    має перекрити цю розбіжність."""
    records = [_period(_PERSON, "ВЛК", _october(1), _october(3), "ВЛК"), _treatment(_october(1), _october(3))]

    results = amc.find_period_mismatches(_week(tmp_path, "ШП", "ШП", "ШП"), records, files_by_kind=_WITH_JOURNAL)

    assert [(r["source_file"], r["dates"]) for r in results] == [("book61", {
        _october(day): ("ШП", "ВЛК") for day in (1, 2, 3)
    })]


def test_journal_name_spelled_differently_is_shown(tmp_path):
    oblik = _write_roster(tmp_path / "ОБЛІК.xlsx", [
        ["Посада1", "матрос", "П'ЯТИЙ П'ятий П'ятий", "ШП", "РВЗ", "РВЗ", "РВЗ", "РВЗ", "РВЗ", "РВЗ"],
    ], header=_WEEK_HEADER)
    records = [_treatment(_october(1), _october(1), pib_raw="ПЯТИЙ Пятий Пятий")]

    results = amc.find_period_mismatches(Timesheet(oblik, "Табель"), records, files_by_kind=_WITH_JOURNAL)

    assert [(r["source_file"], r["sources"], r["addon_pib_raw"]) for r in results] == [
        (_JOURNAL, ["журнал лікування"], "ПЯТИЙ Пятий Пятий"),
    ]


_FOURTH = "ЧЕТВЕРТИЙ Четвертий Четвертий"
_FOURTH_TWO_TYPOS = "ЧЕТВРТИЙ Четвертийй Четвертий"
_FOURTH_ONE_TYPO = "ЧЕТВЕРТИЙ Четвертийй Четвертий"


def _fourth_week(tmp_path, *days):
    cells = [*days, *["РВЗ"] * (7 - len(days))]
    oblik = _write_roster(tmp_path / "ОБЛІК.xlsx", [["Посада1", "матрос", _FOURTH, *cells]], header=_WEEK_HEADER)
    return Timesheet(oblik, "Табель")


def test_two_misspelled_words_are_still_the_same_person(tmp_path):
    """Реальний випадок: у журналі лікування описки і в прізвищі, і в імені,
    однакове лише по батькові. Дні лікування за цим рядком - не "немає запису",
    а різницю написання показує таблиця ПІБ."""
    records = [_treatment(_october(1), _october(3), pib_raw=_FOURTH_TWO_TYPOS)]

    results = amc.find_period_mismatches(_fourth_week(tmp_path, "ШП", "ШП", "ШП"), records, files_by_kind=_WITH_JOURNAL)

    assert [r["addon_pib_raw"] for r in results] == [_FOURTH_TWO_TYPOS]
    assert all(amc._statuses_match(expected, actual) for actual, expected in results[0]["dates"].values())


def test_every_misspelled_row_of_a_person_is_kept(tmp_path):
    """Реальний випадок: два рядки журналу, обидва з різними помилками."""
    records = [
        _treatment(_october(4), None, pib_raw=_FOURTH_ONE_TYPO),
        _treatment(_october(1), _october(3), pib_raw=_FOURTH_TWO_TYPOS),
    ]

    results = amc.find_period_mismatches(_fourth_week(tmp_path, *["ШП"] * 7), records, files_by_kind=_WITH_JOURNAL)

    assert [[r["pib_raw"] for r in result["misspelled"]] for result in results] == [[_FOURTH_TWO_TYPOS, _FOURTH_ONE_TYPO]]


@pytest.mark.parametrize("name, same_person", [
    (_FOURTH_TWO_TYPOS, True),
    ("ЧЕТВРТИЙ Четвертийй Четвертийй", False),  # жодне слово не однакове
    ("ЧЕТВРТИЙ Сьомий Четвертий", False),  # друге слово не схоже
    ("Сьомий Сьомий Четвертий", False),
    # Схоже (0.86), але це те саме слово з іншим закінченням - інше прізвище
    # (реальний випадок у ОБЛІК ППП).
    ("ЧЕТВЕРТИЙЧУК Четвертий Четвертий", False),
])
def test_how_far_a_misspelled_name_may_go(name, same_person):
    words = [(_FOURTH.upper(), _FOURTH.upper().split())]

    assert (amc._misspelled_roster_name(name.upper(), words) is not None) == same_person


def test_a_name_close_to_two_people_is_not_guessed():
    upper = [_FOURTH.upper(), "ЧЕТВЕРТИЙ ЧЕТВЕРТИЙЙЙ ЧЕТВЕРТИЙ"]
    words = [(name, name.split()) for name in upper]

    assert amc._misspelled_roster_name(_FOURTH_TWO_TYPOS.upper(), words) is None


def test_roster_name_finder_understands_typos_and_glued_words():
    """ПІБ книги -> людина Табеля: точне, злите без пробілу чи з опискою; дві
    схожі людини чи нікого - ПІБ книги як є."""
    find = amc.roster_name_finder({_FOURTH.upper(): 2, "П'ЯТИЙ П'ЯТИЙ П'ЯТИЙ": 3})

    assert find(_FOURTH.upper()) == _FOURTH.upper()
    assert find(_FOURTH.upper().replace(" ", "", 1)) == _FOURTH.upper()
    assert find(_FOURTH_TWO_TYPOS.upper()) == _FOURTH.upper()
    assert find("ШОСТИЙ ШОСТИЙ ШОСТИЙ") == "ШОСТИЙ ШОСТИЙ ШОСТИЙ"


def test_misspelled_journal_row_beside_a_correct_one_is_the_same_person(tmp_path):
    """У журналі людина буває кілька разів, тож правильний рядок не доводить,
    що схожий ПІБ - інша людина (інакше дні цього рядка були б "немає запису")."""
    records = [
        _treatment(_october(1), _october(2), pib_raw=_FOURTH),
        _treatment(_october(3), _october(4), pib_raw=_FOURTH_ONE_TYPO),
    ]

    results = amc.find_period_mismatches(
        _fourth_week(tmp_path, "ШП", "ШП", "ШП", "ШП"), records, files_by_kind=_WITH_JOURNAL,
    )

    assert [[r["pib_raw"] for r in result["misspelled"]] for result in results] == [[_FOURTH_ONE_TYPO]]
    assert all(amc._statuses_match(expected, actual) for actual, expected in results[0]["dates"].values())


def test_a_letter_written_with_two_symbols_is_no_name_mismatch(tmp_path):
    """Реальний випадок: у журналі "й" записана двома символами. Це той самий
    ПІБ: рядок звіряється, а в таблиці ПІБ його немає."""
    two_symbols = unicodedata.normalize("NFD", _FOURTH)
    assert two_symbols != _FOURTH
    records = [_treatment(_october(1), _october(2), pib_raw=two_symbols)]

    assert amc.find_period_mismatches(_fourth_week(tmp_path, "ШП", "ШП"), records, files_by_kind=_WITH_JOURNAL) == []


def _report_sheet(tmp_path, results, sheet=_JOURNAL):
    report = str(tmp_path / "mis_match.xlsx")
    amc.write_addon_mismatch_report(results, [], report, source_files=[sheet])
    return load_workbook(report)[sheet]


def test_names_table_shows_every_wrong_spelling_with_its_period(tmp_path):
    """Рішення користувача: у звіті видно кожне неправильне ПІБ файлу, щоб
    виправити його там: де воно, за який період і як правильно."""
    records = [
        _treatment(_october(1), _october(3), pib_raw=_FOURTH_TWO_TYPOS),
        _treatment(_october(4), None, pib_raw=_FOURTH_ONE_TYPO),
    ]
    results = amc.find_period_mismatches(_fourth_week(tmp_path, *["ШП"] * 7), records, files_by_kind=_WITH_JOURNAL)

    ws = _report_sheet(tmp_path, results)

    assert _names_table(ws) == [
        ["журнал лікування: 2026", "—", _FOURTH, _FOURTH_TWO_TYPOS, "01.10.2026 - 03.10.2026"],
        ["журнал лікування: 2026", "—", _FOURTH, _FOURTH_ONE_TYPO, "04.10.2026 - не вказано"],
    ]
    assert ws.cell(row=3, column=3).fill.fgColor.rgb == "00000000"
    assert ws.cell(row=3, column=4).fill.fgColor.rgb == "FFF4CCCC"
    assert ws.column_dimensions["D"].width >= pib_column_width([_FOURTH_TWO_TYPOS])


def test_person_with_only_a_name_difference_is_not_in_the_dates_table(tmp_path):
    results = amc.find_period_mismatches(
        _fourth_week(tmp_path, "ШП"), [_treatment(_october(1), _october(1), pib_raw=_FOURTH_ONE_TYPO)],
        files_by_kind=_WITH_JOURNAL,
    )

    ws = _report_sheet(tmp_path, results)

    assert ws.cell(row=1, column=1).value == "Невідповідності ПІБ"
    assert amc.only_names_differ(results[0])
    assert ws.column_dimensions["E"].width >= len("01.10.2026 - 01.10.2026")


def test_period_mismatch_stays_in_the_dates_table_above_the_names(tmp_path):
    """Людина з розбіжною датою лишається в таблиці за датами, а ПІБ її запису -
    у таблиці ПІБ під нею."""
    results = amc.find_period_mismatches(
        _fourth_week(tmp_path, "ШП", "ШП"), [_treatment(_october(1), _october(1), pib_raw=_FOURTH_ONE_TYPO)],
        files_by_kind=_WITH_JOURNAL,
    )

    ws = _report_sheet(tmp_path, results)

    assert not amc.only_names_differ(results[0])
    assert ws.cell(row=1, column=1).value == "Джерело"
    assert ws.cell(row=2, column=1).value == "Табель (ОБЛІК.xlsx)"
    assert _names_table(ws) == [
        ["журнал лікування: 2026", "—", _FOURTH, _FOURTH_ONE_TYPO, "01.10.2026 - 01.10.2026"],
    ]


def test_no_names_table_when_every_name_is_right(tmp_path):
    results = amc.find_period_mismatches(_fourth_week(tmp_path, "ШП"), [], files_by_kind=_WITH_JOURNAL)

    ws = _report_sheet(tmp_path, results)

    assert [ws.cell(row=row, column=1).value for row in range(1, ws.max_row + 1)].count("Невідповідності ПІБ") == 0


def test_period_rows_of_a_vacation_without_destination_are_not_name_only():
    base = {"roster_pib_raw": _FOURTH, "addon_pib_raw": _FOURTH_ONE_TYPO, "misspelled": [{"pib_raw": _FOURTH_ONE_TYPO}],
            "dates": {_october(1): ("ВП", "ВП")}}

    assert amc.only_names_differ(base)
    assert not amc.only_names_differ({**base, "no_destination": [_october(1)]})
    assert not amc.only_names_differ({**base, "dates": {_october(1): ("РВЗ", "ВП")}})
    assert not amc.only_names_differ({**base, "misspelled": []})


def test_without_the_journal_treatment_statuses_are_not_looked_for_in_it(tmp_path):
    assert amc.find_period_mismatches(_week(tmp_path, "ЗВФН"), [], files_by_kind={"book61": "book61"}) == []


def test_mismatch_report_gives_the_journal_its_own_sheet(tmp_path):
    journal = write_treatment_journal(tmp_path / "журнал.xlsx", {"2026": [(_PERSON, _october(1), _october(2))]})
    oblik = _week(tmp_path, "ШП", "ШП", "ШП").file_path
    report = str(tmp_path / "mis_match.xlsx")

    check_addon_mismatches_file(oblik, [journal], report_file_name=report)

    ws = load_workbook(report)["журнал"]
    day_3 = next(c for c in range(4, ws.max_column + 1) if ws.cell(row=1, column=c).value == datetime(2026, 10, 3))
    assert ws.cell(row=3, column=1).value == "журнал лікування"
    assert (ws.cell(row=2, column=day_3).value, ws.cell(row=3, column=day_3).value) == ("ШП", _NO_TREATMENT_RECORD)


def _training_journal(path):
    wb = Workbook()
    ws = wb.worksheets[0]
    ws.title = "Адаптація"
    ws.append(["ПІБ", "З", "До", "НЦ"])
    ws.append([_PERSON, datetime(2026, 10, 1), datetime(2026, 10, 2), "198"])
    wb.save(str(path))
    return str(path)


def _one_book_of_each_kind(tmp_path):
    return {
        "book61": write_full_book61(tmp_path / "book61.xlsm", {
            "ППД": [[1, "Підрозділ1", "матрос", _PERSON, "ППД", date(2026, 10, 1), None]],
        }),
        "cvs": write_cvs(tmp_path / "cvs.xlsx", {
            MEDICAL_SHEET: [[None, 1, "Підрозділ1", "матрос", _PERSON, "соматика", datetime(2026, 10, 1),
                             "Лікарня", "№1", datetime(2026, 10, 2)]],
        }),
        "journal": _training_journal(tmp_path / "журнал БП.xlsx"),
        ADDON_TREATMENT_JOURNAL_KIND: write_treatment_journal(tmp_path / "журнал.xlsx", {
            "2026": [(_PERSON, datetime(2026, 10, 1), datetime(2026, 10, 2))],
        }),
        ADDON_PPP_KIND: write_ppp_book(tmp_path / "ППП.xlsx", {
            "СТЯГНЕНЯ": [{"pib": _PERSON, "report": "1кп 01.09.2026", "punishment": "догана"}],
        }),
    }


def _cross_checked(books):
    """Книги, які звіряє між собою cross_check_addons: усі, крім ОБЛІК ППП
    (у ній немає періодів)."""
    ppp = _ppp_book_paths(books)
    return [path for path in books if path not in ppp]


def _ppp_book_paths(books):
    return [path for path in books if ppp_reader.is_ppp_book(path)]


def _run_both_checks(tmp_path, books):
    oblik = _week(tmp_path, "ШП", "ШП").file_path
    check = check_addon_mismatches_file(oblik, books, report_file_name=str(tmp_path / "mis_match.xlsx"))
    cross = cross_check_addons(books, roster_path=oblik, report_file_name=str(tmp_path / "addons_mis_match.xlsx"))
    return check, cross


def _mismatches(result):
    return [(record["source_file"], record["roster_pib_raw"], record["dates"]) for record in result.period_mismatches]


@pytest.mark.parametrize("unticked", list(ADDON_BOOK_KINDS))
def test_book_without_a_tick_only_hides_its_own_mismatches(tmp_path, unticked):
    """Прохання користувача 28.12.2026: обирати, з якими книгами звіряти. Книга
    без галочки все одно читається: якби її просто прибрати, решта книг дала б
    хибні розбіжності (на справжніх даних без журналу обліку БП - 32 зайві дні
    за book61)."""
    books = _one_book_of_each_kind(tmp_path)
    oblik = _week(tmp_path, "ШП", "РВЗ", "ППД", "ППД").file_path

    def check(name, kinds):
        return check_addon_mismatches_file(oblik, list(books.values()), report_file_name=str(tmp_path / name), kinds=kinds)

    everything = check("усі.xlsx", None)
    result = check("без однієї.xlsx", tuple(kind for kind in ADDON_BOOK_KINDS if kind != unticked))

    hidden = os.path.splitext(os.path.basename(books[unticked]))[0]
    assert _mismatches(result) == [item for item in _mismatches(everything) if item[0] != hidden]
    assert result.checked_files == [path for kind, path in books.items() if kind != unticked]
    assert result.unticked_books == (ADDON_BOOK_KINDS[unticked],) and result.missing_books == ()
    assert everything.unticked_books == () and len(_mismatches(everything)) > 1


def test_two_books_of_one_kind_are_told_apart_by_their_file_names():
    assert cam._book_names({"ЦВС": "cvs", "ЦВС стара": "cvs", "мій файл": "book61"}) == {
        "ЦВС": "ЦВС (ЦВС)", "ЦВС стара": "ЦВС (ЦВС стара)", "мій файл": "book61"}


def test_book_kinds_of_the_test_set_are_all_the_known_ones(tmp_path):
    assert set(_one_book_of_each_kind(tmp_path)) == set(ADDON_BOOK_KINDS)


@pytest.mark.parametrize("missing_kind", list(ADDON_BOOK_KINDS))
def test_checks_go_on_without_any_one_book(tmp_path, missing_kind):
    """Рішення користувача: якщо якогось файлу немає, звіряються решта."""
    books = _one_book_of_each_kind(tmp_path)
    present = [path for kind, path in books.items() if kind != missing_kind]

    check, cross = _run_both_checks(tmp_path, present)

    assert check.checked_files == present and cross.checked_files == _cross_checked(present)
    assert check.unrecognized_files == [] and cross.unrecognized_files == []
    assert check.missing_books == (ADDON_BOOK_KINDS[missing_kind],)
    # Звірка книг між собою ОБЛІК ППП не звіряє - й відсутньою її не називає.
    assert cross.missing_books == (() if missing_kind == ADDON_PPP_KIND else (ADDON_BOOK_KINDS[missing_kind],))


@pytest.mark.parametrize("only_kind", list(ADDON_BOOK_KINDS))
def test_checks_go_on_with_a_single_book(tmp_path, only_kind):
    book = _one_book_of_each_kind(tmp_path)[only_kind]

    check, cross = _run_both_checks(tmp_path, [book])

    assert check.checked_files == [book] and cross.checked_files == _cross_checked([book])
    assert ADDON_BOOK_KINDS[only_kind] not in check.missing_books
    assert len(check.missing_books) == len(ADDON_BOOK_KINDS) - 1


def test_with_every_book_nothing_is_named_as_missing(tmp_path):
    check, cross = _run_both_checks(tmp_path, list(_one_book_of_each_kind(tmp_path).values()))

    assert check.missing_books == () and cross.missing_books == ()


# --- у звіті статуси, а не види оплати -----------------------------------------


def _day_cells(ws, day, first_row=2):
    """(рядок Табеля, рядок книги) колонки дати day у записі, що починається з first_row."""
    col = next(c for c in range(4, ws.max_column + 1) if ws.cell(row=1, column=c).value == datetime(2026, 10, day))
    return ws.cell(row=first_row, column=col), ws.cell(row=first_row + 1, column=col)


def _book61_sheet(tmp_path, results):
    report = str(tmp_path / "mis_match.xlsx")
    amc.write_addon_mismatch_report(results, [], report, source_files=["book61"])
    return load_workbook(report)["book61"]


@pytest.mark.parametrize("category", [30, 70, 100, 170])
def test_report_shows_rvz_instead_of_a_duty_payment(tmp_path, category):
    """Рішення користувача: 30/70/100/170 - вид оплати людини на службі, а
    звіт читають за статусами."""
    results = amc.find_period_mismatches(_week(tmp_path, category), [_period(_PERSON, "ШП", _october(1), _october(1), "ШП")])

    table_cell, book_cell = _day_cells(_book61_sheet(tmp_path, results), 1)

    assert (table_cell.value, book_cell.value) == ("РВЗ", "ШП")


@pytest.mark.parametrize("value, behind", [
    (10, "ППД"), (10, "ВД"), (10, "Адап"), (10, "НОВ"), ("10_МЕД", "ШП"), ("10_МЕД", "ЛМР"), ("10_МЕД", "ВЛК"),
    ("100_БПШП", "БПШП"), ("100_ВПБП", "ВПБП"),
])
def test_report_shows_the_status_instead_of_a_payment_value(tmp_path, value, behind):
    timesheet = _week(tmp_path, value)
    timesheet.statuses_behind_numbers = {(2, _october(1)): behind} if value == 10 else {}
    timesheet.statuses_behind_categories = {} if value == 10 else {(2, _october(1)): behind}
    records = [_period(_PERSON, "СЗЧ", _october(1), _october(1), "СЗЧ")]

    table_cell, book_cell = _day_cells(_book61_sheet(tmp_path, amc.find_period_mismatches(timesheet, records)), 1)

    assert (table_cell.value, book_cell.value) == (behind, "СЗЧ")


def test_green_day_shows_the_status_too(tmp_path):
    timesheet = _week(tmp_path, 10, "РВЗ")
    timesheet.statuses_behind_numbers = {(2, _october(1)): "ППД"}
    records = [_period(_PERSON, "ППД", _october(1), _october(1), "ППД"), _period(_PERSON, "СЗЧ", _october(2), _october(2), "СЗЧ")]

    table_cell, _book_cell = _day_cells(_book61_sheet(tmp_path, amc.find_period_mismatches(timesheet, records)), 1)

    assert table_cell.value == "ППД"
    assert table_cell.fill.fgColor.rgb == "00000000"


def test_grey_day_shows_the_status_too(tmp_path):
    """День, який цей файл не звіряв, а колонка є через іншу дату."""
    oblik = _write_roster(tmp_path / "ОБЛІК.xlsx", [
        ["Посада1", "матрос", _PERSON, 100, 10, "РВЗ", "РВЗ", "РВЗ", "РВЗ", "РВЗ"],
        ["Посада2", "матрос", "ДРУГИЙ Другий Другий", "РВЗ", 100, "РВЗ", "РВЗ", "РВЗ", "РВЗ", "РВЗ"],
    ], header=_WEEK_HEADER)
    timesheet = Timesheet(oblik, "Табель")
    timesheet.statuses_behind_numbers = {(2, _october(2)): "ВД"}
    records = [
        _period(_PERSON, "ШП", _october(1), _october(1), "ШП"),
        _period("ДРУГИЙ Другий Другий", "ШП", _october(2), _october(2), "ШП"),
    ]

    ws = _book61_sheet(tmp_path, amc.find_period_mismatches(timesheet, records))
    first_row = next(row for row in range(2, ws.max_row + 1) if ws.cell(row=row, column=3).value == _PERSON)

    table_cell, _book_cell = _day_cells(ws, 2, first_row)
    assert table_cell.value == "ВД"
    assert table_cell.fill.fgColor.rgb == "FFF2F2F2"


def test_comparison_still_uses_the_value_of_the_file(tmp_path):
    """Статус лише для показу: 10 і ВД у книзі - збіг, як і раніше."""
    timesheet = _week(tmp_path, 10)
    timesheet.statuses_behind_numbers = {(2, _october(1)): "ППД"}

    results = amc.find_period_mismatches(timesheet, [_period(_PERSON, "ВД", _october(1), _october(1), "ВД")])

    assert results == []


def test_report_keeps_a_value_with_an_unknown_status(tmp_path):
    """Без рапортів статус за 10 невідомий, а вгадувати його не можна."""
    results = amc.find_period_mismatches(_week(tmp_path, 10), [_period(_PERSON, "СЗЧ", _october(1), _october(1), "СЗЧ")])

    table_cell, _book_cell = _day_cells(_book61_sheet(tmp_path, results), 1)

    assert table_cell.value == 10


def test_report_names_the_statuses_when_a_book_expects_a_payment_category(tmp_path):
    """Журнал обліку БП: "закордон" - категорія 10, а не статус."""
    results = amc.find_period_mismatches(_week(tmp_path, "СЗЧ"), [_period(_PERSON, 10, _october(1), _october(1), "Фахова підготовка", "book61")])

    _table_cell, book_cell = _day_cells(_book61_sheet(tmp_path, results), 1)

    assert set(str(book_cell.value).split("/")) >= {"ППД", "ВД", "БЗВП", "НОВ", "Адап"}


# --- ВЛК під час відпустки ---------------------------------------------------------


_LEAVES = ["ВП", "ВПС", "ВПСЗ", "ВПБП"]


def _vlk(book="cvs", day=1):
    return {**_period(_PERSON, "ВЛК", _october(day), _october(day), "ВЛК", book), "arrival_date": _october(day)}


@pytest.mark.parametrize("book", ["cvs", "book61"])
@pytest.mark.parametrize("leave", _LEAVES)
def test_leave_in_the_timesheet_has_priority_over_vlk_of_any_book(tmp_path, leave, book):
    """Рішення користувача: періоди йдуть паралельно, відпустка будь-якого типу
    важливіша. Реальний випадок: ВПСЗ у Табелі, ВЛК у ЦВС, направлення №6068."""
    assert amc.find_period_mismatches(_week(tmp_path, leave), [_vlk(book)]) == []


def test_leave_paid_as_a_combat_injury_is_the_same_leave(tmp_path):
    """ВПСЗ, яку підрозділ подає як ВПБП: у файлі для виплат це 100_ВПБП, а
    звірка стройової бачить той самий день як ВПСЗ."""
    timesheet = _week(tmp_path, "100_ВПБП")
    timesheet.statuses_behind_categories = {(2, _october(1)): "ВПСЗ"}

    assert amc.find_period_mismatches(timesheet, [_vlk()]) == []


@pytest.mark.parametrize("value, behind", [
    ("ВПСЗ", None), ("ВПБП", None), ("ШП", None), ("БПШП", None),
    ("100_ВПБП", None), ("100_БПШП", None), ("10_МЕД", "ШП"),
])
def test_rozp_in_the_book_against_treatment_or_health_leave_is_not_a_mismatch(tmp_path, value, behind):
    """Рішення користувача: "Розп" у книзі addons, а в Табелі ВПСЗ/ВПБП/ШП/БПШП
    (чи їхня форма в ОБЛІК для виплат; ШП там буває 10_МЕД) - не розбіжність."""
    timesheet = _week(tmp_path, value, value)
    if behind:
        timesheet.statuses_behind_categories = {(2, _october(1)): behind, (2, _october(2)): behind}
    rozp = _period(_PERSON, "Розп", _october(1), _october(2), source_sheet="Алф2 (Розп)")

    assert amc.find_period_mismatches(timesheet, [rozp]) == []


def test_rozp_in_the_book_against_another_medical_category_is_a_mismatch(tmp_path):
    """10_МЕД за ЛМР - не зі STATUSES_OVER_ROZP, тож розбіжність лишається."""
    timesheet = _week(tmp_path, "10_МЕД")
    timesheet.statuses_behind_categories = {(2, _october(1)): "ЛМР"}
    rozp = _period(_PERSON, "Розп", _october(1), _october(1), source_sheet="Алф2 (Розп)")

    results = amc.find_period_mismatches(timesheet, [rozp])

    assert [r["dates"][_october(1)] for r in results] == [("10_МЕД", "Розп")]


@pytest.mark.parametrize("book_status", ["ВПСЗ", "ШП", "БПШП"])
def test_treatment_in_the_book_against_rozp_in_the_table_is_a_mismatch(tmp_path, book_status):
    """Рішення користувача: навпаки - у книзі лікування чи відпустка за станом
    здоров'я, а в Табелі "Розп" - розбіжність."""
    record = _period(_PERSON, book_status, _october(1), _october(1), source_sheet=book_status)

    results = amc.find_period_mismatches(_week(tmp_path, "Розп"), [record])

    assert [r["dates"][_october(1)] for r in results] == [("Розп", book_status)]


@pytest.mark.parametrize("status", [*_LEAVES, "100_ВПБП", " впсз "])
def test_leave_is_recognized_in_any_form(status):
    """100_ВПБП - так ВПБП записаний у файлі для виплат."""
    assert amc._is_leave(status) is True


@pytest.mark.parametrize("status", ["ШП", "ВЛК", "РВЗ", "ППД", 100, None])
def test_other_statuses_are_not_a_leave(status):
    assert amc._is_leave(status) is False


@pytest.mark.parametrize("status", ["ШП", "РВЗ", "ППД"])
def test_vlk_gives_way_only_to_a_leave(tmp_path, status):
    results = amc.find_period_mismatches(_week(tmp_path, status), [{**_vlk(), "arrival_date": None}])

    assert [r["dates"][_october(1)] for r in results] == [(status, "ВЛК")]


def test_number_against_vlk_stays_a_mismatch(tmp_path):
    """У клітинці 100, за якою немає статусу: це не відпустка."""
    results = amc.find_period_mismatches(_week(tmp_path, 100), [{**_vlk(), "arrival_date": None}])

    assert [r["dates"][_october(1)] for r in results] == [(100, "ВЛК")]


def test_only_vlk_gives_way_to_a_leave(tmp_path):
    record = {**_period(_PERSON, "ШП", _october(1), _october(1), "ШП", "book61"), "arrival_date": None}

    results = amc.find_period_mismatches(_week(tmp_path, "ВПСЗ"), [record])

    assert [r["dates"][_october(1)] for r in results] == [("ВПСЗ", "ШП")]


@pytest.mark.parametrize("leave", _LEAVES)
def test_leave_in_the_timesheet_has_priority_over_the_treatment_journal(tmp_path, leave):
    """Статусу в журналі немає: будь-який його запис."""
    timesheet = _week(tmp_path, leave, leave, leave)

    assert amc.find_period_mismatches(timesheet, [_treatment(_october(1), _october(3))], files_by_kind=_WITH_JOURNAL) == []


def test_leave_after_an_open_journal_record_has_priority_too(tmp_path):
    """Запис без виписки тягнеться до кінця місяця, а людина вже у відпустці."""
    timesheet = _week(tmp_path, "ШП", *["ВПСЗ"] * 6)

    assert amc.find_period_mismatches(timesheet, [_treatment(_october(1), None)], files_by_kind=_WITH_JOURNAL) == []


def test_journal_gives_way_only_to_a_leave(tmp_path):
    results = amc.find_period_mismatches(
        _week(tmp_path, "ШП", "ППД", "ШП"), [_treatment(_october(1), _october(3))], files_by_kind=_WITH_JOURNAL,
    )

    assert [r["dates"][_october(2)] for r in results] == [("ППД", ADDON_TREATMENT_JOURNAL_STATUS)]


def test_books_and_timesheet_end_to_end(tmp_path):
    """Від книг до результату: ЦВС зі справжнім направленням і журнал лікування."""
    oblik = _write_roster(tmp_path / "ОБЛІК.xlsx", [
        ["Посада1", "матрос", _PERSON, "ВПСЗ", "РВЗ", "РВЗ", "РВЗ", "РВЗ", "РВЗ", "РВЗ"],
        ["Посада2", "матрос", "ДРУГИЙ Другий Другий", "ВП", "РВЗ", "РВЗ", "РВЗ", "РВЗ", "РВЗ", "РВЗ"],
    ], header=_WEEK_HEADER)
    cvs = write_cvs(tmp_path / "cvs.xlsx", {VLK_SHEET: [
        [1, _PERSON, "матрос", datetime(2026, 10, 1), datetime(2026, 10, 1), "№1 від 01.10.2026", None, "№6068"],
    ]})
    journal = write_treatment_journal(tmp_path / "журнал.xlsx", {"2026": [
        ("ДРУГИЙ Другий Другий", datetime(2026, 10, 1), datetime(2026, 10, 1)),
    ]})

    result = check_addon_mismatches_file(oblik, [cvs, journal], report_file_name=str(tmp_path / "mis_match.xlsx"))

    assert result.period_mismatches == []


# --- ДТЛ - довготривале лікування ------------------------------------------------


@pytest.mark.parametrize("book_status", ["ВПБП", "ВПСЗ", "ШП", "БПШП", "ВЛК", "ЛМР"])
def test_long_treatment_in_the_timesheet_fits_every_treatment_status(tmp_path, book_status):
    """Рішення користувача: ДТЛ рівнозначний цим статусам."""
    records = [_period(_PERSON, book_status, _october(1), _october(3), "ШП")]

    assert amc.find_period_mismatches(_week(tmp_path, "ДТЛ", "ДТЛ", "ДТЛ"), records) == []


@pytest.mark.parametrize("book_status", [ADDON_NON_COMBAT_TREATMENT_STATUS, ADDON_TREATMENT_JOURNAL_STATUS])
def test_long_treatment_fits_books_that_allow_several_statuses(book_status):
    assert amc._statuses_match(book_status, "ДТЛ") is True


@pytest.mark.parametrize("book_status", ["ВП", "СЗЧ", "ВД", "ППД", "РВЗ"])
def test_long_treatment_does_not_fit_anything_else(book_status):
    assert amc._statuses_match(book_status, "ДТЛ") is False


def test_long_treatment_does_not_make_treatment_statuses_equal():
    """ДТЛ не об'єднує ці статуси між собою: ШП і ВЛК лишаються різними."""
    assert amc._statuses_match("ШП", "ВЛК") is False
    assert amc._statuses_match("ВЛК", "БПШП") is False


def test_long_treatment_needs_no_record_in_any_book(tmp_path):
    results = amc.find_period_mismatches(
        _week(tmp_path, "ДТЛ", "ДТЛ"), [],
        files_by_kind={"book61": "book61", "journal": "journal", ADDON_TREATMENT_JOURNAL_KIND: _JOURNAL},
    )

    assert results == []


# --- IGNORE_LISTS (resources/data.json) ------------------------------------------

_SECOND = "ДРУГИЙ Другий Другий"
_LONG_JOURNAL = "ЖУРНАЛ обліку на лікуванні 1"
_KIND_BY_FILE = {_LONG_JOURNAL: ADDON_TREATMENT_JOURNAL_KIND, "book61": "book61"}


def _ignore(book_kind, start, end, pib_raw=_PERSON):
    return (book_kind, pib_raw, start, end)


def _two_people_without_a_journal_record(tmp_path):
    """ПЕРШИЙ і ДРУГИЙ на ШП 01-03.10, а в журналі лікування - нічого."""
    oblik = _write_roster(tmp_path / "ОБЛІК.xlsx", [
        ["Посада1", "матрос", _PERSON, "ШП", "ШП", "ШП", "РВЗ", "РВЗ", "РВЗ", "РВЗ"],
        ["Посада2", "матрос", _SECOND, "ШП", "ШП", "ШП", "РВЗ", "РВЗ", "РВЗ", "РВЗ"],
    ], header=_WEEK_HEADER)
    return amc.find_period_mismatches(
        Timesheet(oblik, "Табель"), [], files_by_kind={ADDON_TREATMENT_JOURNAL_KIND: _LONG_JOURNAL},
    )


def test_ignored_period_removes_only_those_dates_of_that_person(tmp_path):
    """Список - на тип книги, а не на ім'я файлу; період включно."""
    results = amc.drop_ignored_dates(
        _two_people_without_a_journal_record(tmp_path),
        [_ignore(ADDON_TREATMENT_JOURNAL_KIND, _october(1), _october(2))], _KIND_BY_FILE,
    )

    assert {r["roster_pib_raw"]: sorted(r["dates"]) for r in results} == {
        _PERSON: [_october(3)],
        _SECOND: [_october(1), _october(2), _october(3)],
    }


def test_person_ignored_for_every_mismatching_date_is_not_in_the_report(tmp_path):
    results = amc.drop_ignored_dates(_two_people_without_a_journal_record(tmp_path), [
        _ignore(ADDON_TREATMENT_JOURNAL_KIND, _october(1), _october(1)),
        _ignore(ADDON_TREATMENT_JOURNAL_KIND, _october(2), _october(30)),
    ], _KIND_BY_FILE)

    assert [r["roster_pib_raw"] for r in results] == [_SECOND]


@pytest.mark.parametrize("ignore", [
    _ignore("book61", date(2026, 10, 1), date(2026, 10, 31)),
    _ignore(ADDON_TREATMENT_JOURNAL_KIND, date(2026, 10, 4), date(2026, 10, 31)),
    _ignore(ADDON_TREATMENT_JOURNAL_KIND, date(2026, 10, 1), date(2026, 10, 31), pib_raw="ТРЕТІЙ Третій Третій"),
], ids=["another-book", "another-period", "another-person"])
def test_ignore_entry_for_another_book_period_or_person_changes_nothing(tmp_path, ignore):
    results = _two_people_without_a_journal_record(tmp_path)

    assert amc.drop_ignored_dates(results, [ignore], _KIND_BY_FILE) == results


def test_ignored_name_matches_regardless_of_spacing_and_case(tmp_path):
    results = amc.drop_ignored_dates(
        _two_people_without_a_journal_record(tmp_path),
        [_ignore(ADDON_TREATMENT_JOURNAL_KIND, _october(1), _october(31), pib_raw="  перший  Перший перший ")],
        _KIND_BY_FILE,
    )

    assert [r["roster_pib_raw"] for r in results] == [_SECOND]


def test_ignored_dates_keep_a_differently_spelled_name_in_the_report(tmp_path):
    """Інше написання ПІБ від дат не залежить - таблиця ПІБ його показує й далі."""
    oblik = _write_roster(tmp_path / "ОБЛІК.xlsx", [
        ["Посада1", "матрос", "П'ЯТИЙ П'ятий П'ятий", "РВЗ", "РВЗ", "РВЗ", "РВЗ", "РВЗ", "РВЗ", "РВЗ"],
    ], header=_WEEK_HEADER)
    records = [_period("ПЯТИЙ Пятий Пятий", "ВП", _october(1), _october(2))]
    results = amc.find_period_mismatches(Timesheet(oblik, "Табель"), records)

    kept = amc.drop_ignored_dates(
        results, [_ignore("book61", _october(1), _october(31), "П'ЯТИЙ П'ятий П'ятий")], _KIND_BY_FILE,
    )

    assert len(results) == 1 and len(results[0]["dates"]) == 2
    assert len(kept) == 1 and kept[0]["dates"] == {} and amc.only_names_differ(kept[0])


def test_check_skips_ignored_dates_whatever_the_book_file_is_called(tmp_path):
    """Наскрізно: книга впізнається за вмістом, тож ім'я файлу журналу будь-яке;
    список іншої книги для тієї самої людини аркуш журналу не змінює."""
    journal = write_treatment_journal(tmp_path / "будь-яка назва 2027.xlsx", {"2026": []})
    oblik = _write_roster(tmp_path / "ОБЛІК.xlsx", [
        ["Посада1", "матрос", _PERSON, "ШП", "ШП", "РВЗ", "РВЗ", "РВЗ", "РВЗ", "РВЗ"],
        ["Посада2", "матрос", _SECOND, "ШП", "РВЗ", "РВЗ", "РВЗ", "РВЗ", "РВЗ", "РВЗ"],
    ], header=_WEEK_HEADER)
    report = str(tmp_path / "mis_match.xlsx")

    result = check_addon_mismatches_file(oblik, [journal], report_file_name=report, ignore_list=[
        _ignore(ADDON_TREATMENT_JOURNAL_KIND, _october(1), _october(2)),
        _ignore("book61", _october(1), _october(2), pib_raw=_SECOND),
    ])

    assert [r["roster_pib_raw"] for r in result.period_mismatches] == [_SECOND]
    ws = load_workbook(report)["будь-яка назва 2027"]
    assert [ws.cell(row=r, column=3).value for r in range(2, ws.max_row + 1) if ws.cell(row=r, column=3).value] == [
        _SECOND,
    ]


def test_every_ignore_list_is_for_a_known_book():
    import constants

    assert list(constants.ADDON_IGNORE_LIST_KEYS) == [
        "BOOK_61", "CVS", "COMBAT_TRAINING_JOURNAL", "TREATMENT_JOURNAL", "PPP",
    ]
    assert sorted(constants.ADDON_IGNORE_LIST_KEYS.values()) == sorted(ADDON_BOOK_KINDS)


def test_ignore_list_is_read_from_data_json(monkeypatch):
    import constants

    monkeypatch.setitem(constants._DATA, "IGNORE_LISTS", {
        "BOOK_61": [],
        "CVS": [],
        "COMBAT_TRAINING_JOURNAL": [{"period": "01.10.2026", "name": _SECOND}],
        "TREATMENT_JOURNAL": [
            {"period": "05.11.2026", "name": _PERSON},
            {"period": "31.10.2026 - 30.11.2026", "name": _SECOND},
        ],
    })

    assert constants._addon_ignore_list() == (
        ("journal", _SECOND, date(2026, 10, 1), date(2026, 10, 1)),
        (ADDON_TREATMENT_JOURNAL_KIND, _PERSON, date(2026, 11, 5), date(2026, 11, 5)),
        (ADDON_TREATMENT_JOURNAL_KIND, _SECOND, date(2026, 10, 31), date(2026, 11, 30)),
    )


def test_unit_check_lists_are_separate_from_the_addon_books(monkeypatch):
    import constants

    monkeypatch.setitem(constants._DATA, "IGNORE_LISTS", {
        "BOOK_61": [{"period": "01.10.2026", "name": _SECOND}],
        "UNIT_REPORTS": [{"period": "17.12.2026", "name": _PERSON}],
        "UNIT_SCHEDULES": [{"period": "01.12.2026-03.12.2026", "name": _SECOND}],
    })

    assert constants._addon_ignore_list() == (("book61", _SECOND, date(2026, 10, 1), date(2026, 10, 1)),)
    assert constants._unit_ignore_list(constants.UNIT_REPORTS_IGNORE_KEY) == (
        (_PERSON, date(2026, 12, 17), date(2026, 12, 17)),)
    assert constants._unit_ignore_list(constants.UNIT_SCHEDULES_IGNORE_KEY) == (
        (_SECOND, date(2026, 12, 1), date(2026, 12, 3)),)


def test_missing_ignore_list_ignores_nothing(monkeypatch):
    import constants

    monkeypatch.delitem(constants._DATA, "IGNORE_LISTS", raising=False)

    assert constants._addon_ignore_list() == ()


@pytest.mark.parametrize("ignore_lists", [
    [{"period": "05.11.2026", "name": _PERSON}],
    {"TREATMENT_JOURNAL": {"period": "05.11.2026", "name": _PERSON}},
    {"Журнал лікування": [{"period": "05.11.2026", "name": _PERSON}]},
    {"book61": []},
    {"TREATMENT_JOURNAL": [_PERSON]},
    {"TREATMENT_JOURNAL": [{"period": "05.11.2026", "name": " "}]},
    {"TREATMENT_JOURNAL": [{"date": "05.11.2026", "name": _PERSON}]},
    {"TREATMENT_JOURNAL": [{"period": "05.112026", "name": _PERSON}]},
    {"TREATMENT_JOURNAL": [{"period": "31.11.2026", "name": _PERSON}]},
    {"TREATMENT_JOURNAL": [{"period": "30.11.2026-01.11.2026", "name": _PERSON}]},
], ids=["not-an-object", "not-a-list", "file-name-as-key", "lowercase-key", "bare-name", "blank-name", "no-period",
        "date-missing-dot", "no-such-day", "start-after-end"])
def test_malformed_ignore_list_is_an_error_instead_of_being_skipped(monkeypatch, ignore_lists):
    import constants

    monkeypatch.setitem(constants._DATA, "IGNORE_LISTS", ignore_lists)

    with pytest.raises(ValueError):
        constants._addon_ignore_list()


# --- до дати, обраної на старті --------------------------------------------------

def test_days_after_the_date_chosen_at_the_start_are_not_checked(tmp_path):
    """Рішення користувача 08.12.2026: mis_match.xlsx - з першої дати Табеля
    (останній день попереднього місяця) по дату, обрану на старті; дні після
    неї не звіряються."""
    timesheet = _week(tmp_path)  # РВЗ 01-07.10
    records = [_period(_PERSON, "ВП", _october(4), _october(7))]

    assert _flagged_days(amc.find_period_mismatches(timesheet, records)) == {4, 5, 6, 7}
    assert _flagged_days(amc.find_period_mismatches(timesheet, records, until=_october(5))) == {4, 5}
    assert amc.find_period_mismatches(timesheet, records, until=_october(3)) == []


def test_date_chosen_before_the_timesheet_checks_no_days(tmp_path):
    timesheet = _week(tmp_path)

    assert amc.checked_date_columns(timesheet, date(2026, 9, 30)) == []
    assert amc.find_period_mismatches(timesheet, [_period(_PERSON, "ВП", _october(1), _october(7))],
                                      until=date(2026, 9, 30)) == []


def test_check_file_reports_the_checked_days_and_writes_only_them(tmp_path):
    book61 = write_full_book61(tmp_path / "book61.xlsm", {
        "ВП": [[1, "Підрозділ1", "матрос", _PERSON, "від", _october(1), _october(7), None,
                "Друга частина щорічної відпустки"]],
    })
    oblik = _write_roster(tmp_path / "ОБЛІК.xlsx", [["Посада1", "матрос", _PERSON, *["РВЗ"] * 7]],
                          header=_WEEK_HEADER)
    report = str(tmp_path / "mis_match.xlsx")

    result = check_addon_mismatches_file(oblik, [book61], report_file_name=report, ignore_list=(),
                                         until=_october(3))

    assert result.checked_days == (_october(1), _october(3))
    (record,) = result.period_mismatches
    assert sorted(record["dates"]) == [_october(1), _october(2), _october(3)]
    headers = [cell.value for cell in load_workbook(report)["book61"][1]]
    assert headers[3:8] == ["Ігнорувати", *(datetime(2026, 10, day) for day in (1, 2, 3)), None]


# --- ОБЛІК ППП -------------------------------------------------------------------

_PPP = "ОБЛІК ППП"
_WITH_PPP = {ADDON_PPP_KIND: _PPP}
_PPP_RECORD_SHEETS = {"alcohol": "СТЯГНЕНЯ", "arrest": "СТЯГНЕНЯ", "szch": "СЗЧ", "missing": "ЗНИКЛІ БЕЗВІСТІ",
                      "combat": "ТРАМИ-ПОРАНЕННЯ"}
_NO_ALCOHOL_RECORD = "немає запису про алкоголь чи наркотики за цей місяць"
_NO_ARREST_RECORD = "немає запису про арешт"
_NO_COMBAT_RECORD = "немає запису про поранення чи бойове травмування на аркуші ТРАМИ-ПОРАНЕННЯ"
_MONTH_TURN_HEADER = ["ПОСАДА", "ЗВАННЯ", "ПІБ", datetime(2026, 9, 30), datetime(2026, 10, 1), datetime(2026, 10, 2)]


@pytest.fixture
def ppp_rules(monkeypatch):
    """Стандартна група "ОБЛІК ППП: має бути запис" (utils/default_statuses.py),
    хоч би що зараз було в НАЛАШТУВАННЯ.xlsx користувача."""
    monkeypatch.setattr(amc, "ADDON_PPP_RULES", {
        "Задув.": "alcohol", "Аршт": "arrest", "СЗЧ": "szch", "БЗ": "missing", "БПШП": "combat", "ВПБП": "combat",
    })


def _ppp(rule, start, end=None, pib_raw=_PERSON, sheet=None):
    """Запис ОБЛІК ППП, як його дає content/ppp_reader.py::read_period_records."""
    return {
        "pib_raw": pib_raw, "status": ppp_reader.RULE_STATUSES[rule], "start_date": start, "end_date": end,
        "source_file": _PPP, "source_sheet": sheet or _PPP_RECORD_SHEETS[rule], "kind": ADDON_PPP_KIND,
        "ppp_rule": rule, "free_text": False, "row": 3,
    }


def _ppp_days(results):
    """{число: (статус Табеля, що шукалось)} аркуша ОБЛІК ППП."""
    return {day.day: pair for result in results if result["source_file"] == _PPP for day, pair in result["dates"].items()}


@pytest.mark.parametrize("value, label, source", [
    ("Задув.", _NO_ALCOHOL_RECORD, _PPP),
    ("Задув", _NO_ALCOHOL_RECORD, _PPP),  # без крапки, як буває в Табелі
    ("Аршт", _NO_ARREST_RECORD, _PPP),
    ("СЗЧ", "немає запису на аркуші СЗЧ", f"{_PPP}: СЗЧ"),
    ("БЗ", "немає запису на аркуші ЗНИКЛІ БЕЗВІСТІ", f"{_PPP}: ЗНИКЛІ БЕЗВІСТІ"),
    ("БПШП", _NO_COMBAT_RECORD, f"{_PPP}: ТРАМИ-ПОРАНЕННЯ"),
    ("ВПБП", _NO_COMBAT_RECORD, f"{_PPP}: ТРАМИ-ПОРАНЕННЯ"),
    ("100_БПШП", _NO_COMBAT_RECORD, f"{_PPP}: ТРАМИ-ПОРАНЕННЯ"),
])
def test_ppp_status_without_a_record_is_reported(tmp_path, ppp_rules, value, label, source):
    """Рішення користувача 08.12.2026: статус групи "ОБЛІК ППП: має бути
    запис" має підтверджувати запис ППП. Мітка каже, що саме шукалось."""
    results = amc.find_period_mismatches(_week(tmp_path, value), [], files_by_kind=_WITH_PPP)

    assert [(r["source_file"], r["sources"], r["dates"]) for r in results] == [
        (_PPP, [source], {_october(1): (value, label)}),
    ]


@pytest.mark.parametrize("value, record", [
    ("Задув", _ppp("alcohol", _october(20))),  # будь-який день місяця події
    ("Аршт", _ppp("arrest", _october(10))),  # рапорт - за 9 днів після початку
    ("СЗЧ", _ppp("szch", _october(1))),
    ("БЗ", _ppp("missing", date(2024, 8, 2))),
    ("БПШП", _ppp("combat", _october(14))),
    ("100_ВПБП", _ppp("combat", date(2026, 6, 11))),
])
def test_ppp_record_confirms_its_status(tmp_path, ppp_rules, value, record):
    assert amc.find_period_mismatches(_week(tmp_path, value, value, value), [record], files_by_kind=_WITH_PPP) == []


@pytest.mark.parametrize("status, rule", [("СЗЧ", "szch"), ("БЗ", "missing")])
@pytest.mark.parametrize("start, end, flagged", [
    (_october(15), None, []),  # 01.10 - рівно за 14 днів до рапорту
    (_october(16), None, [1]),
    (date(2026, 9, 20), _october(3), [4, 5, 6, 7]),  # після повернення
], ids=["14-days-before", "15-days-before", "after-the-return"])
def test_absence_record_covers_two_weeks_before_the_report_to_the_return(tmp_path, ppp_rules, status, rule, start,
                                                                         end, flagged):
    """Рапорт у ППП пишуть у день початку чи пізніше (реальні дані: СЗЧ - на
    0-5 днів, зниклі безвісти - на 1-11), тож запис підтверджує і 14 днів до себе."""
    results = amc.find_period_mismatches(
        _week(tmp_path, *[status] * 7), [_ppp(rule, start, end)], files_by_kind=_WITH_PPP,
    )

    assert sorted(_ppp_days(results)) == flagged


def test_absence_day_without_a_record_names_the_last_record_of_the_sheet(tmp_path, ppp_rules):
    """Реальний випадок: у Табелі СЗЧ з 26.11-07.12, а останній запис аркуша
    СЗЧ - 25.11. Дата в мітці одразу показує, що ППП, можливо, ще не дописали.
    Аркуш названо так, як у книзі."""
    records = [_ppp("szch", date(2026, 9, 1), date(2026, 9, 3), pib_raw=_SECOND, sheet="СЗЧ 2026"),
               _ppp("szch", date(2026, 9, 10), date(2026, 9, 12), pib_raw=_SECOND, sheet="СЗЧ 2026")]

    results = amc.find_period_mismatches(_week(tmp_path, "СЗЧ"), records, files_by_kind=_WITH_PPP)

    assert [(r["sources"], r["dates"]) for r in results] == [([f"{_PPP}: СЗЧ 2026"], {
        _october(1): ("СЗЧ", "немає запису на аркуші СЗЧ 2026 (останній запис аркуша - 10.09.2026)"),
    })]


@pytest.mark.parametrize("event, flagged", [
    (_october(5), []),  # 30.09 - не місяць події, але лише за 5 днів до неї
    (_october(20), [30]),
    (date(2026, 11, 2), [1, 2, 30]),
], ids=["days-before-the-event", "previous-month", "another-month"])
def test_alcohol_record_confirms_zaduv_in_the_month_of_the_event(tmp_path, ppp_rules, event, flagged):
    """Рішення користувача: запис про алкоголь - "Задув." у будь-який день
    місяця події, а кінця попереднього місяця - лише за 14 днів до події."""
    oblik = _write_roster(tmp_path / "ОБЛІК.xlsx", [["Посада1", "матрос", _PERSON, "Задув.", "Задув.", "Задув."]],
                          header=_MONTH_TURN_HEADER)

    results = amc.find_period_mismatches(Timesheet(oblik, "Табель"), [_ppp("alcohol", event)], files_by_kind=_WITH_PPP)

    assert sorted(_ppp_days(results)) == flagged


def test_alcohol_record_expects_zaduv_for_the_whole_month_of_the_event(tmp_path, ppp_rules):
    """Рішення користувача "увесь місяць події" - і в інший бік: інше значення
    в звірені дні цього місяця - теж розбіжність."""
    results = amc.find_period_mismatches(
        _week(tmp_path, "РВЗ", "Задув.", "Задув."), [_ppp("alcohol", _october(2))], files_by_kind=_WITH_PPP,
    )

    assert [(r["source_file"], r["sources"], r["dates"]) for r in results] == [(_PPP, [f"{_PPP}: СТЯГНЕНЯ"], {
        _october(day): ("РВЗ", "Задув.") for day in (1, 4, 5, 6, 7)
    })]


@pytest.mark.parametrize("event", [_october(20), date(2026, 9, 15)], ids=["after-the-checked-days", "another-month"])
def test_alcohol_record_outside_the_checked_days_expects_nothing(tmp_path, ppp_rules, event):
    assert amc.find_period_mismatches(_week(tmp_path), [_ppp("alcohol", event)], files_by_kind=_WITH_PPP) == []


@pytest.mark.parametrize("behind", ["ВПБП", None])
def test_number_is_checked_by_the_status_behind_it(tmp_path, ppp_rules, behind):
    """100 - і РВЗ, і БПШП: з ППП звіряється статус за числом, і його ж
    показує розбіжність; без рапортів статусу немає - і звірки теж."""
    timesheet = _week(tmp_path, 100)
    if behind is not None:
        timesheet.statuses_behind_numbers = {(2, _october(1)): behind}

    results = amc.find_period_mismatches(timesheet, [], files_by_kind=_WITH_PPP)

    assert _ppp_days(results) == ({1: (behind, _NO_COMBAT_RECORD)} if behind else {})


def test_ppp_records_change_no_other_check(tmp_path, ppp_rules):
    """Записи ППП - окрема звірка: їх не бачить ні спільна шкала книг (СЗЧ з
    ППП не перекриває ВП з book61), ні журнал лікування (запис про поранення -
    не запис журналу)."""
    timesheet = _week(tmp_path, "СЗЧ", "СЗЧ", "БПШП")
    books = {"book61": "book61", **_WITH_JOURNAL}
    book61 = [_period(_PERSON, "ВП", _october(1), _october(2))]

    without = amc.find_period_mismatches(timesheet, book61, files_by_kind=books)
    with_ppp = amc.find_period_mismatches(
        timesheet, [*book61, _ppp("szch", _october(1)), _ppp("combat", _october(3))],
        files_by_kind={**books, **_WITH_PPP},
    )

    assert {r["source_file"] for r in without} == {"book61", _JOURNAL}
    assert with_ppp == without


def test_without_the_ppp_book_its_statuses_are_not_looked_for(tmp_path, ppp_rules):
    timesheet = _week(tmp_path, "Задув.", "Аршт", "СЗЧ", "БЗ")

    assert amc.find_period_mismatches(timesheet, [], files_by_kind=_WITH_JOURNAL) == []


def test_only_statuses_of_the_group_are_checked(tmp_path, monkeypatch):
    """Статус, прибраний з групи "ОБЛІК ППП: має бути запис", з ППП не
    звіряється; без "Задув." у групі запис про алкоголь Задув. не вимагає.
    Порожня група - звірки з ППП немає зовсім."""
    timesheet = _week(tmp_path, "СЗЧ", "БЗ", "Аршт")
    records = [_ppp("alcohol", _october(1))]

    monkeypatch.setattr(amc, "ADDON_PPP_RULES", {"СЗЧ": "szch"})
    assert sorted(_ppp_days(amc.find_period_mismatches(timesheet, records, files_by_kind=_WITH_PPP))) == [1]

    monkeypatch.setattr(amc, "ADDON_PPP_RULES", {})
    assert amc.find_period_mismatches(timesheet, records, files_by_kind=_WITH_PPP) == []


def test_ppp_days_can_be_ignored(tmp_path, ppp_rules):
    """Таблиця "Ігнорування addons" з книгою "ОБЛІК ППП" (ключ "PPP")."""
    results = amc.find_period_mismatches(_week(tmp_path, "СЗЧ", "СЗЧ"), [], files_by_kind=_WITH_PPP)

    kept = amc.drop_ignored_dates(results, [_ignore(ADDON_PPP_KIND, _october(1), _october(1))],
                                  {_PPP: ADDON_PPP_KIND})

    assert [sorted(r["dates"]) for r in kept] == [[_october(2)]]


def test_ppp_ignore_list_is_read(monkeypatch):
    import constants

    monkeypatch.setitem(constants._DATA, "IGNORE_LISTS", {"PPP": [{"period": "01.10.2026", "name": _PERSON}]})

    assert constants._addon_ignore_list() == ((ADDON_PPP_KIND, _PERSON, _october(1), _october(1)),)


def test_misspelled_ppp_name_is_in_the_names_table(tmp_path, ppp_rules):
    oblik = _write_roster(tmp_path / "ОБЛІК.xlsx", [
        ["Посада1", "матрос", "П'ЯТИЙ П'ятий П'ятий", "СЗЧ", "РВЗ", "РВЗ", "РВЗ", "РВЗ", "РВЗ", "РВЗ"],
    ], header=_WEEK_HEADER)
    records = [_ppp("szch", _october(1), _october(1), pib_raw="ПЯТИЙ Пятий Пятий")]

    results = amc.find_period_mismatches(Timesheet(oblik, "Табель"), records, files_by_kind=_WITH_PPP)

    assert _names_table(_report_sheet(tmp_path, results, _PPP)) == [
        [f"{_PPP}: СЗЧ", "—", "П'ЯТИЙ П'ятий П'ятий", "ПЯТИЙ Пятий Пятий", "01.10.2026 - 01.10.2026"],
    ]


def test_misspelled_ppp_row_beside_a_correct_one_is_the_same_person(tmp_path, ppp_rules):
    """Людина буває в ППП кілька разів (як і в журналі лікування), тож
    правильний рядок не доводить, що схожий ПІБ - інша людина."""
    records = [_ppp("szch", _october(1), pib_raw=_FOURTH), _ppp("arrest", _october(2), pib_raw=_FOURTH_ONE_TYPO)]

    results = amc.find_period_mismatches(_fourth_week(tmp_path, "СЗЧ", "Аршт"), records, files_by_kind=_WITH_PPP)

    assert [([r["pib_raw"] for r in result["misspelled"]], result["dates"]) for result in results] == [
        ([_FOURTH_ONE_TYPO], {}),
    ]


def test_name_in_a_sentence_of_the_misc_sheet_is_the_roster_person(tmp_path, ppp_rules):
    """Аркуш "РІЗНЕ": у колонці ПІБ - речення, ПІБ у ньому відмінюється."""
    record = {**_ppp("alcohol", _october(2), sheet="РІЗНЕ"), "free_text": True,
              "pib_raw": "керування в стані сп'яніння матросом ПЕРШИМ Першим Першим"}

    results = amc.find_period_mismatches(_week(tmp_path, "Задув.", "РВЗ"), [record], files_by_kind=_WITH_PPP)

    assert [(r["addon_pib_raw"], r["misspelled"], sorted(_ppp_days([r]))) for r in results] == [
        (_PERSON, [], [2, 3, 4, 5, 6, 7]),
    ]


def test_sentence_without_anyone_from_the_roster_is_skipped(tmp_path, ppp_rules):
    record = {**_ppp("alcohol", _october(1), sheet="РІЗНЕ"), "free_text": True, "pib_raw": "втрата майна"}

    results = amc.find_period_mismatches(_week(tmp_path, "Задув."), [record], files_by_kind=_WITH_PPP)

    assert _ppp_days(results) == {1: ("Задув.", _NO_ALCOHOL_RECORD)}


def test_mismatch_report_gives_the_ppp_book_its_own_sheet(tmp_path, ppp_rules):
    """Наскрізно: книга впізнається за вмістом (назва файлу будь-яка), її
    розбіжності - на її аркуші звіту, і "звірено без" її не називає."""
    ppp = write_ppp_book(tmp_path / "ОБЛІК ППП 1.xlsx", {"СЗЧ": [{"pib": _SECOND, "report": "1кп 25.09.2026"}]})
    oblik = _week(tmp_path, "СЗЧ", "СЗЧ").file_path
    report = str(tmp_path / "mis_match.xlsx")

    result = check_addon_mismatches_file(oblik, [ppp], report_file_name=report, ignore_list=())

    assert ADDON_BOOK_KINDS[ADDON_PPP_KIND] not in result.missing_books
    ws = load_workbook(report)["ОБЛІК ППП 1"]
    day_2 = next(c for c in range(4, ws.max_column + 1) if ws.cell(row=1, column=c).value == datetime(2026, 10, 2))
    assert ws.cell(row=3, column=1).value == "ОБЛІК ППП 1: СЗЧ"
    assert (ws.cell(row=2, column=day_2).value, ws.cell(row=3, column=day_2).value) == (
        "СЗЧ", "немає запису на аркуші СЗЧ (останній запис аркуша - 25.09.2026)",
    )


# --- ВЛК без документа, день прибуття, НеВип ----------------------------------

def test_vlk_without_a_document_yet_covers_every_vlk_day(tmp_path):
    """Рішення користувача 23.12.2026 (реальний випадок): ЦВС - "Дата
    проходження ВЛК" і порожня клітинка документа, людина з ВЛК ще не
    прибула, а звірка щодня писала "немає запису на аркуші ВЛК"."""
    cvs = write_cvs(tmp_path / "cvs.xlsx", {VLK_SHEET: [
        [1, _PERSON, "матрос", datetime(2026, 9, 25), datetime(2026, 10, 1), None, None],
    ]})
    oblik = _write_roster(tmp_path / "ОБЛІК.xlsx", [["Посада1", "матрос", _PERSON, *["ВЛК"] * 7]],
                          header=_WEEK_HEADER)

    result = check_addon_mismatches_file(oblik, [cvs], report_file_name=str(tmp_path / "mis_match.xlsx"),
                                         ignore_list=())

    assert result.period_mismatches == [] and result.report_path is None


def _vlk_until_arrival(*records):
    """ВЛК ПЕРШОГО: book61 01.10-05.10, ЦВС - документ від 05.10 (запис ЦВС -
    останнім, як у реальних книгах: на шкалі 05.10 він поверх book61)."""
    return [
        {**_period(_PERSON, "ВЛК", _october(1), _october(5), "ВЛК"), "arrival_date": _october(5)},
        *records,
        {**_period(_PERSON, "ВЛК", _october(5), _october(5), "ВЛК", "cvs"), "arrival_date": _october(5)},
    ]


def test_next_status_starting_on_the_arrival_day_is_not_a_mismatch(tmp_path):
    """Реальний випадок: ЦВС - документ ВЛК від 18.12, book61 - ВЛК по 18.12 і
    ППД з 18.12, у Табелі 18.12 - 10 (ППД), а звірка чекала ВЛК. День прибуття -
    уже й перший день наступного запису. Без такого запису ППД у день прибуття
    з ВЛК - розбіжність, як і була."""
    timesheet = _week(tmp_path, "ВЛК", "ВЛК", "ВЛК", "ВЛК", "ППД", "ППД", "ППД")

    next_status = _period(_PERSON, "ППД", _october(5), None, "ППД")
    assert amc.find_period_mismatches(timesheet, _vlk_until_arrival(next_status)) == []
    assert _flagged_days(amc.find_period_mismatches(timesheet, _vlk_until_arrival())) == {5}


def test_not_paid_status_is_checked_as_the_status_behind_it(tmp_path):
    """НеВип (content/payment_eligibility.py::correct_payments) - лише вид оплати,
    як і 10_МЕД: звіряється статус за колишньою виплатою. Статусу за ним
    немає (без рапортів) - день не звіряється, як і порожній."""
    timesheet = _week(tmp_path, "10_МЕД", PAYMENT_NOT_PAID_STATUS, PAYMENT_NOT_PAID_STATUS)
    timesheet.statuses_behind_categories.update({(2, _october(day)): "ШП" for day in (1, 2)})
    treatment = {**_period(_PERSON, "ШП", _october(1), _october(3), "ШП"), "arrival_date": _october(3)}
    leave = _period(_PERSON, "ВП", _october(1), _october(3))

    assert amc.find_period_mismatches(timesheet, [treatment]) == []
    [record] = amc.find_period_mismatches(timesheet, [leave])
    assert record["dates"] == {_october(1): ("10_МЕД", "ВП"), _october(2): ("ШП", "ВП")}
    assert [record["tabel_values"][_october(day)] for day in (1, 2)] == ["ШП", "ШП"]


# --- "Ігнорувати" й текст тому, хто веде книгу, під таблицями аркуша ----------


def _book_lines(path, book="book61"):
    ws = load_workbook(path)[book]
    return [ws.cell(row=row, column=1).value for row in range(1, ws.max_row + 1)]


@pytest.mark.parametrize("saved", [None, _october(2)], ids=["saved-unknown", "saved-before-the-last-day"])
def test_book_sheet_has_the_ignore_choice_and_the_message_for_the_book(tmp_path, saved):
    """Прохання користувача 29.12.2026: "Ігнорувати" - у mis_match.xlsx, а
    тексти - під таблицями, а не окремими .txt. Книга, збережена раніше за
    дні розбіжності, їх ще може не мати - у тексті їх немає."""
    record = {
        "source_file": "book61", "sources": ["book61: ВП"], "roster_pidrozdil": "Підрозділ1",
        "roster_pib_raw": "ПЕРШИЙ Перший Перший", "addon_pib_raw": "ПЕРШИЙ Перший Перший",
        "dates": {_october(1): ("ППД", "ВП"), _october(2): ("ППД", "ВП"),
                  _october(5): ("ВП", "немає запису на аркуші ВП")},
    }
    path = str(tmp_path / "mis_match.xlsx")

    amc.write_addon_mismatch_report([record], [], path, source_files=["book61"], checks_by_file={"book61": "BOOK_61"},
                                    saved_on={"book61": saved}, book_names={"book61": "Книга 61"})

    ws = load_workbook(path)["book61"]
    assert ws.cell(row=1, column=4).value == "Ігнорувати"
    assert [str(validation.sqref) for validation in ws.data_validations.dataValidation] == ["D2"]
    lines = _book_lines(path)
    start = lines.index(MESSAGE_TITLE)
    expected = ["Книга «Книга 61»: внесіть або виправте, будь ласка, записи:",
                "Підрозділ1 ПЕРШИЙ Перший Перший - 01.10-02.10 - ВП виправити на ППД"]
    if saved is None:
        expected.append("    ВП за 05.10 - внести запис на аркуш ВП")
    assert [line for line in lines[start + 1:] if line] == expected
    note = "Книгу збережено 02.10.2026: записів за пізніші дні в ній може ще не бути"
    assert any(str(line).startswith(note) for line in lines) == (saved is not None)


def test_ignore_choice_of_a_book_sheet_is_read_back(tmp_path):
    record = {
        "source_file": "book61", "sources": ["book61: ВП"], "roster_pidrozdil": "Підрозділ1",
        "roster_pib_raw": "ПЕРШИЙ Перший Перший", "addon_pib_raw": "ПЕРШИЙ Перший Перший",
        "dates": {_october(1): ("ППД", "ВП"), _october(2): ("ППД", "ППД"), _october(3): ("ППД", "ВП")},
    }
    path = str(tmp_path / "mis_match.xlsx")
    amc.write_addon_mismatch_report([record], [], path, source_files=["book61"], checks_by_file={"book61": "BOOK_61"})

    wb = load_workbook(path)
    wb["book61"]["D2"] = DAYS
    wb.save(path)

    # Збіг 02.10 ігнорувати нема чого - лише дні, що не б'ються.
    assert read_marks(path) == [Mark(IGNORE_TABLE, "BOOK_61", "ПЕРШИЙ Перший Перший", _october(day), _october(day))
                                for day in (1, 3)]


@pytest.mark.parametrize("written, right, request_text", [
    ("Стрілець", "Кулеметник", "Стрілець виправити на Кулеметник"),
    (None, "Стрілець", "вписати Стрілець"),
    ("Стрілець", "", "Стрілець, а в обліку не вказано"),
], ids=["differs", "empty-in-the-book", "empty-in-oblik"])
def test_book_request_never_shows_a_dash_for_an_empty_cell(written, right, request_text):
    """Тим, хто веде книгу, порожнє - словами, а не "— виправити на ..."."""
    assert amc._alf1_request("посада", written, right) == f"аркуш «Алф1», посада: {request_text}"
