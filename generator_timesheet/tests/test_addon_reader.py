from datetime import date, datetime, time

import pytest
from book61_fixtures import (
    ALF2_HEADER,
    ALL_SHEET_HEADERS,
    PPD_HEADER,
    RREZ_HEADER,
    SHP_HEADER,
    SZCH_HEADER,
    VD_HEADER,
    VLK_HEADER,
    VP_HEADER,
    VTRATY_HEADER,
    VTRATY_STATUS_CHANGE_HEADER,
    write_book61,
    write_full_book61,
)

import content.addon_reader as ar


def test_implausible_future_dates_are_likely_year_typos():
    """Реальні випадки: виписка "05.07.2027" при лікуванні з 30.06.2026,
    відпустка до "03.12.2028" - далеко в майбутньому; відпустка, що
    закінчиться через місяць-два, - ні."""
    today = date(2026, 10, 26)
    assert ar.is_implausible_future_date(date(2027, 7, 5), today)
    assert not ar.is_implausible_future_date(date(2026, 12, 5), today)
    assert not ar.is_implausible_future_date(None, today)
    typo = {"start_date": date(2026, 6, 30), "end_date": date(2027, 7, 5)}
    open_period = {"start_date": date(2026, 10, 1), "end_date": None}
    leave = {"start_date": date(2026, 10, 7), "end_date": date(2026, 12, 5)}
    assert ar.implausible_date_records([typo, open_period, leave], today) == [typo]
    reversed_period = {"start_date": date(2026, 10, 15), "end_date": date(2025, 10, 20), "end_before_start": True}
    assert ar.implausible_date_records([reversed_period], today) == [reversed_period]


def test_is_book61_workbook_requires_every_sheet_the_readers_open(tmp_path):
    assert ar.is_book61_workbook(ar.load_addon_workbook(write_full_book61(tmp_path / "full.xlsm", {})))
    partial = write_book61(tmp_path / "partial.xlsm", {"ВП": (VP_HEADER, []), "Алф2": (ALF2_HEADER, [])})
    assert not ar.is_book61_workbook(ar.load_addon_workbook(partial))


def test_as_date_handles_datetime_date_and_other_values():
    assert ar._as_date(datetime(2026, 8, 1, 12, 30)) == date(2026, 8, 1)
    assert ar._as_date(date(2026, 8, 1)) == date(2026, 8, 1)
    assert ar._as_date(None) is None
    assert ar._as_date("08.01.2026") is None


def test_order_date_from_cell_takes_embedded_and_real_dates():
    """Реальний випадок (book61.xlsm, аркуш Алф2): у колонці "Дата, наказ
    розпорядження, виключення" здебільшого вільний текст із вбудованою датою,
    але буває і справжня дата Excel."""
    assert ar._order_date_from_cell("Виключений із списків 31.10.2023") == date(2023, 10, 31)
    assert ar._order_date_from_cell(datetime(2026, 8, 1)) == date(2026, 8, 1)
    assert ar._order_date_from_cell(date(2026, 8, 1)) == date(2026, 8, 1)
    assert ar._order_date_from_cell("щось без дати") is None
    assert ar._order_date_from_cell(None) is None


def test_end_date_from_cell_prefers_a_plain_date():
    assert ar._end_date_from_cell(date(2026, 7, 18)) == date(2026, 7, 18)
    assert ar._end_date_from_cell(datetime(2026, 7, 18, 9, 0)) == date(2026, 7, 18)


def test_end_date_from_cell_extracts_a_single_embedded_date():
    """Реальний випадок (book61.xlsm, аркуш ВД): "Дата прибуття" - вільний
    текст "у ППД з 18.07.2026", а не чиста дата-комірка."""
    assert ar._end_date_from_cell("у ППД з 18.07.2026") == date(2026, 7, 18)
    assert ar._end_date_from_cell("у СЗЧ з 09.03.2026") == date(2026, 3, 9)


def test_end_date_from_cell_prefers_the_last_embedded_date():
    """Реальний випадок (book61.xlsm, аркуш ШП): "надходження 27.06.2026,
    виписка 15.07.2026" - релевантна (кінець періоду) дата - ДРУГА
    (виписка), а не перша (надходження)."""
    assert ar._end_date_from_cell("надходження 27.06.2026, виписка 15.07.2026") == date(2026, 7, 15)


def test_end_date_from_cell_returns_none_without_any_embedded_date():
    """Реальні випадки (book61.xlsm): "продовжено"/"до окремого
    розпорядження"/"ТВО"/"-" - дійсно немає конкретної дати завершення -
    period МАЄ лишитись відкритим (None), а не хибно щось вигадувати."""
    assert ar._end_date_from_cell("продовжено") is None
    assert ar._end_date_from_cell("до окремого розпорядження") is None
    assert ar._end_date_from_cell("-") is None
    assert ar._end_date_from_cell(None) is None


# --- read_vp_family_periods -------------------------------------------------


def test_read_vp_family_periods_resolves_status_from_type_column(tmp_path):
    path = write_book61(tmp_path / "book61.xlsm", {"ВП": (VP_HEADER, [
        [1, "Підрозділ1", "матрос", "ПЕРШИЙ Перший Перший", "від", date(2026, 7, 1), date(2026, 7, 20), date(2026, 7, 19),
         "Перша частина щорічної відпустки"],
        [2, "Підрозділ1", "матрос", "ДРУГИЙ Другий Другий", "від", date(2026, 7, 1), date(2026, 7, 20), date(2026, 7, 19),
         "За станом здоров'я"],
        [3, "Підрозділ1", "матрос", "ТРЕТІЙ Третій Третій", "від", date(2026, 7, 1), date(2026, 7, 20), date(2026, 7, 19),
         "За сімейними обставинами"],
        [4, "Підрозділ1", "матрос", "ЧЕТВЕРТИЙ Четвертий Четвертий", "від", date(2026, 7, 1), date(2026, 7, 20), date(2026, 7, 19),
         "Соціальна відпустка"],
    ])})
    wb = ar.load_addon_workbook(path)

    records = ar.read_vp_family_periods(wb)

    statuses = {r["pib_raw"]: r["status"] for r in records}
    assert statuses == {
        "ПЕРШИЙ Перший Перший": "ВП",
        "ДРУГИЙ Другий Другий": "ВПСЗ",
        "ТРЕТІЙ Третій Третій": "ВПС",
        "ЧЕТВЕРТИЙ Четвертий Четвертий": "ВП",  # Соціальна відпустка -> звичайний ВП
    }
    first = records[0]
    assert first["start_date"] == date(2026, 7, 1)
    assert first["end_date"] == date(2026, 7, 18)  # "Дата прибуття" 19.07 - 1 день
    assert first["source_sheet"] == "ВП"


def test_read_vp_family_periods_falls_back_to_08_ranku_minus_one_day_when_arrival_date_missing(tmp_path):
    """Рішення користувача: "Дата 08 ранку" - ранок, коли
    людина вже на місці, тож останній день відпустки - на день раніше."""
    path = write_book61(tmp_path / "book61.xlsm", {"ВП": (VP_HEADER, [
        [1, "Підрозділ1", "матрос", "ПЕРШИЙ Перший Перший", "від", date(2026, 7, 1), date(2026, 7, 20), None,
         "Перша частина щорічної відпустки"],
    ])})
    wb = ar.load_addon_workbook(path)

    records = ar.read_vp_family_periods(wb)

    assert records[0]["end_date"] == date(2026, 7, 19)


def test_only_the_08_ranku_date_makes_that_day_a_planned_return(tmp_path):
    """Реальний випадок: ВП 10.11, "Дата 08 ранку" 27.11, "Дата прибуття"
    порожня - 27.11 лише плановий день повернення ("planned_return"). Із
    записаним прибуттям такого дня немає; на ВД (кінець без зсуву) - теж."""
    path = write_full_book61(tmp_path / "book61.xlsm", {
        "ВП": [
            [1, "Підрозділ1", "матрос", "ПЕРШИЙ Перший Перший", "від", date(2026, 11, 10), date(2026, 11, 27), None,
             "Друга частина щорічної відпустки"],
            [2, "Підрозділ1", "матрос", "ДРУГИЙ Другий Другий", "від", date(2026, 11, 10), date(2026, 11, 27),
             date(2026, 11, 27), "Друга частина щорічної відпустки"],
        ],
        "ВД": [[1, "Підрозділ1", "матрос", "ТРЕТІЙ Третій Третій", "вдр", date(2026, 11, 1), date(2026, 11, 20), None,
                "10"]],
    })
    wb = ar.load_addon_workbook(path)

    vp = ar.read_vp_family_periods(wb)

    assert [(r["end_date"], r.get("planned_return")) for r in vp] == [
        (date(2026, 11, 26), date(2026, 11, 27)),
        (date(2026, 11, 26), None),
    ]
    assert "planned_return" not in ar.read_vd_periods(wb)[0]


def test_read_vd_periods_keeps_the_book61_end_date_as_is(tmp_path):
    """Зсув будь-якої дати кінця на день - лише для аркуша ВП (рішення користувача); на ВД чиста дата лишається як є."""
    path = write_book61(tmp_path / "book61.xlsm", {"ВД": (VD_HEADER, [
        [1, "Підрозділ1", "матрос", "ПЕРШИЙ Перший Перший", "вдр", date(2026, 7, 1), date(2026, 7, 20), None, "10"],
    ])})
    wb = ar.load_addon_workbook(path)

    assert ar.read_vd_periods(wb)[0]["end_date"] == date(2026, 7, 20)


def test_read_vp_family_periods_skips_rows_without_a_pib_or_start_date(tmp_path):
    path = write_book61(tmp_path / "book61.xlsm", {"ВП": (VP_HEADER, [
        [1, "Підрозділ1", "матрос", None, "від", date(2026, 7, 1), None, None, "Перша частина щорічної відпустки"],
        [2, "Підрозділ1", "матрос", "ПЕРШИЙ Перший Перший", "від", None, None, None, "Перша частина щорічної відпустки"],
    ])})
    wb = ar.load_addon_workbook(path)

    assert ar.read_vp_family_periods(wb) == []


def test_read_vp_family_periods_skips_a_leave_the_person_did_not_depart_on(tmp_path):
    """Рішення користувача 23.12.2026 (реальний випадок): "Дата прибуття" -
    "не вибув" (будь-який регістр і пробіли, "не вибула"), бо людина в
    шпиталі: відпустки не було, рядок не читається. Решта рядків - як були."""
    leave = "Перша частина щорічної відпустки"
    path = write_book61(tmp_path / "book61.xlsm", {"ВП": (VP_HEADER, [
        [1, "П1", "матрос", "ПЕРШИЙ Перший Перший", "від", date(2026, 12, 15), date(2027, 1, 1), "не вибув", leave],
        [2, "П1", "матрос", "ДРУГИЙ Другий Другий", "від", date(2026, 12, 15), date(2027, 1, 1), " Не  вибула ", leave],
        [3, "П1", "матрос", "ТРЕТІЙ Третій Третій", "від", date(2026, 12, 15), date(2027, 1, 1), date(2026, 12, 30),
         leave],
        [4, "П1", "матрос", "ЧЕТВЕРТИЙ Четвертий Четвертий", "від", date(2026, 12, 15), date(2027, 1, 1),
         "у СЗЧ з 20.12.2026", leave],
    ])})

    records = ar.read_vp_family_periods(ar.load_addon_workbook(path))

    assert [(r["pib_raw"], r["end_date"]) for r in records] == [
        ("ТРЕТІЙ Третій Третій", date(2026, 12, 29)), ("ЧЕТВЕРТИЙ Четвертий Четвертий", date(2026, 12, 19)),
    ]


# --- read_vd_periods ---------------------------------------------------------


def test_read_vd_periods_distinguishes_vd_from_navchannya_by_payment_column(tmp_path):
    """Реальний випадок (map рядки 12+15): "Виплата" = "10" -> дійсно "ВД";
    "навчання" -> ОБЛІК МАЄ казати "Навч", не "ВД"."""
    path = write_book61(tmp_path / "book61.xlsm", {"ВД": (VD_HEADER, [
        [1, "Підрозділ1", "матрос", "ПЕРШИЙ Перший Перший", "вдр", date(2026, 7, 1), None, date(2026, 7, 10), "10"],
        [2, "Підрозділ1", "матрос", "ДРУГИЙ Другий Другий", "вдр", date(2026, 7, 1), None, date(2026, 7, 10), "навчання"],
        [3, "Підрозділ1", "матрос", "ТРЕТІЙ Третій Третій", "вдр", date(2026, 7, 1), None, date(2026, 7, 10), None],
    ])})
    wb = ar.load_addon_workbook(path)

    records = ar.read_vd_periods(wb)

    statuses = {r["pib_raw"]: r["status"] for r in records}
    assert statuses == {
        "ПЕРШИЙ Перший Перший": "ВД",
        "ДРУГИЙ Другий Другий": "Навч",
        "ТРЕТІЙ Третій Третій": "ВД",  # порожня "Виплата" - за замовчуванням ВД
    }


def test_read_vd_periods_takes_the_status_from_the_tabel_when_not_departed(tmp_path):
    """Рішення користувача: "Виплата" = "не вибув" (чи "не
    вибула"): людина фактично не вибула, статус бере Табель (ANY_STATUS)."""
    path = write_book61(tmp_path / "book61.xlsm", {"ВД": (VD_HEADER, [
        [1, "Підрозділ1", "матрос", "ПЕРШИЙ Перший Перший", "вдр", date(2026, 10, 1), None, date(2026, 10, 10), "не вибув"],
        [2, "Підрозділ1", "матрос", "ДРУГИЙ Другий Другий", "вдр", date(2026, 10, 1), None, date(2026, 10, 10), " Не  вибула "],
        [3, "Підрозділ1", "матрос", "ТРЕТІЙ Третій Третій", "вдр", date(2026, 10, 1), None, date(2026, 10, 10), "10"],
    ])})
    wb = ar.load_addon_workbook(path)

    statuses = {r["pib_raw"]: r["status"] for r in ar.read_vd_periods(wb)}

    assert statuses == {
        "ПЕРШИЙ Перший Перший": ar.ANY_STATUS,
        "ДРУГИЙ Другий Другий": ar.ANY_STATUS,
        "ТРЕТІЙ Третій Третій": "ВД",
    }


def test_read_vd_periods_closes_the_period_on_a_free_text_arrival_date(tmp_path):
    """Реальний випадок: "Дата прибуття" - вільний текст "у ППД з
    18.07.2026", а не чиста дата-комірка. Період МАЄ закритись, а не
    лишитись відкритим (інакше хибно перевірявся б аж до останньої
    колонки-дати ПОТОЧНОГО Табеля) - 17.07: з 18.07 людина вже на ППД."""
    path = write_book61(tmp_path / "book61.xlsm", {"ВД": (VD_HEADER, [
        [1, "Підрозділ1", "лейтенант", "ПЕРШИЙ Перший Перший", "вдр", date(2026, 7, 12), None,
         "у ППД з 18.07.2026", None],
    ])})
    wb = ar.load_addon_workbook(path)

    records = ar.read_vd_periods(wb)

    assert records[0]["end_date"] == date(2026, 7, 17)


def test_arrival_date_is_set_only_for_an_unshifted_end_date(tmp_path):
    """День прибуття - лише коли кінець записано датою: для тексту "у
    <статус> з <дата>" (перехід в інший статус) - None."""
    path = write_book61(tmp_path / "book61.xlsm", {"ВД": (VD_HEADER, [
        [1, "Підрозділ1", "матрос", "ПЕРШИЙ Перший Перший", "вдр", date(2026, 10, 1), None, date(2026, 10, 5), "10"],
        [2, "Підрозділ1", "матрос", "ДРУГИЙ Другий Другий", "вдр", date(2026, 10, 1), None, "у лік з 05.10.2026", "10"],
    ])})
    wb = ar.load_addon_workbook(path)

    by_pib = {r["pib_raw"]: r for r in ar.read_vd_periods(wb)}

    assert by_pib["ПЕРШИЙ Перший Перший"]["arrival_date"] == date(2026, 10, 5)
    assert by_pib["ДРУГИЙ Другий Другий"]["arrival_date"] is None


def test_trip_without_an_actual_end_keeps_its_planned_end_apart(tmp_path):
    """Реальний випадок: вибуття 14.09, "Дата кінця" 14.10, а "Дата прибуття"
    порожня чи "продовжено". Фактичного кінця книга не знає (end_date None), але
    далі за "Дата кінця" нічого не підтверджує (planned_end), а сам цей день -
    можливий день прибуття."""
    path = write_book61(tmp_path / "book61.xlsm", {"ВД": (VD_HEADER, [
        [1, "Підрозділ1", "матрос", "ПЕРШИЙ Перший Перший", "вдр", date(2026, 9, 14), None, None, 10, date(2026, 10, 14)],
        [2, "Підрозділ1", "матрос", "ДРУГИЙ Другий Другий", "вдр", date(2026, 9, 14), None, "продовжено", 10,
         date(2026, 10, 14)],
        [3, "Підрозділ1", "матрос", "ТРЕТІЙ Третій Третій", "вдр", date(2026, 9, 14), "продовжено вдр на 30 діб",
         "продовжено", 10, date(2026, 10, 14)],
    ])})
    wb = ar.load_addon_workbook(path)

    records = ar.read_vd_periods(wb)

    assert [(r["end_date"], r["planned_end"], r["arrival_date"]) for r in records] == [
        (None, date(2026, 10, 14), date(2026, 10, 14)),
    ] * 3


def test_actual_end_of_a_trip_beats_the_planned_one(tmp_path):
    """Людина повернулась раніше за "Дата кінця": важить факт ("Дата прибуття",
    а без неї - "Дата 08 ранку"), план не потрібен."""
    path = write_book61(tmp_path / "book61.xlsm", {"ВД": (VD_HEADER, [
        [1, "Підрозділ1", "матрос", "ПЕРШИЙ Перший Перший", "вдр", date(2026, 9, 14), None, date(2026, 10, 5), 10,
         date(2026, 10, 14)],
        [2, "Підрозділ1", "матрос", "ДРУГИЙ Другий Другий", "вдр", date(2026, 9, 14), date(2026, 10, 6), None, 10,
         date(2026, 10, 14)],
    ])})
    wb = ar.load_addon_workbook(path)

    records = ar.read_vd_periods(wb)

    assert [r["end_date"] for r in records] == [date(2026, 10, 5), date(2026, 10, 6)]
    assert not any("planned_end" in r for r in records)


def test_trip_until_further_notice_stays_open(tmp_path):
    """Реальний випадок: "до окремого розпорядження" і порожня "Дата кінця" -
    кінця справді немає. Старіша книга без такої колонки - так само."""
    header_without_plan = [name for name in VD_HEADER if name != "Дата кінця"]
    row = [1, "Підрозділ1", "матрос", "ПЕРШИЙ Перший Перший", "вдр", date(2026, 11, 1), "до окремого розпорядження",
           None, "навчання"]
    for name, header in (("book61.xlsm", VD_HEADER), ("older.xlsm", header_without_plan)):
        wb = ar.load_addon_workbook(write_book61(tmp_path / name, {"ВД": (header, [row])}))

        record = ar.read_vd_periods(wb)[0]

        assert (record["end_date"], record["planned_end"], record["arrival_date"]) == (None, None, None)


def test_read_ppd_periods_ends_the_day_before_the_departure_date(tmp_path):
    """Реальний випадок: "Дата вибуття з ППД" 09.10 - у цей день Табель уже
    показує новий статус, тож ППД - до 08.10."""
    path = write_book61(tmp_path / "book61.xlsm", {"ППД": (PPD_HEADER, [
        [1, "Підрозділ1", "матрос", "ПЕРШИЙ Перший Перший", "ППД", date(2026, 10, 8), date(2026, 10, 9)],
    ])})
    wb = ar.load_addon_workbook(path)

    assert ar.read_ppd_periods(wb)[0]["end_date"] == date(2026, 10, 8)


def test_free_text_transition_end_closes_the_period_the_day_before(tmp_path):
    """Реальний випадок: ППД "Дата вибуття з ППД" - "у вдр з 09.10.2026" -
    09.10 уже перший день відрядження, тож ППД - до 08.10. ШП-текст
    "надходження ..., виписка ..." - не перехід, без зсуву; ВП (і так
    зсувається на день) - не зсувається вдруге."""
    path = write_book61(tmp_path / "book61.xlsm", {
        "ППД": (PPD_HEADER, [[1, "Підрозділ1", "матрос", "ПЕРШИЙ Перший Перший", "ППД", date(2026, 10, 1),
                              "у вдр з 09.10.2026"]]),
        "ШП": (SHP_HEADER, [[1, "Підрозділ1", "матрос", "ПЕРШИЙ Перший Перший", "лік", date(2026, 6, 27),
                             "надходження 27.06.2026, виписка 15.07.2026"]]),
        "ВП": (VP_HEADER, [[1, "Підрозділ1", "матрос", "ПЕРШИЙ Перший Перший", "від", date(2026, 7, 1), None,
                            "у лік з 17.07.2026", "Перша частина щорічної відпустки"]]),
    })
    wb = ar.load_addon_workbook(path)

    assert ar.read_ppd_periods(wb)[0]["end_date"] == date(2026, 10, 8)
    assert ar.read_shp_family_periods(wb)[0]["end_date"] == date(2026, 7, 15)
    assert ar.read_vp_family_periods(wb)[0]["end_date"] == date(2026, 7, 16)


# --- read_shp_family_periods -------------------------------------------------


def test_read_shp_family_periods_splits_shp_and_bpshp_by_bchs_column(tmp_path):
    path = write_book61(tmp_path / "book61.xlsm", {"ШП": (SHP_HEADER, [
        [1, "Підрозділ1", "матрос", "ПЕРШИЙ Перший Перший", "лік", date(2026, 7, 1), date(2026, 7, 10)],
        [2, "Підрозділ1", "матрос", "ДРУГИЙ Другий Другий", "ЛП", date(2026, 7, 1), None],
        [3, "Підрозділ1", "матрос", "ТРЕТІЙ Третій Третій", "щось інше", date(2026, 7, 1), date(2026, 7, 10)],
    ])})
    wb = ar.load_addon_workbook(path)

    records = ar.read_shp_family_periods(wb)

    statuses = {r["pib_raw"]: r["status"] for r in records}
    assert statuses == {"ПЕРШИЙ Перший Перший": "ШП", "ДРУГИЙ Другий Другий": "БПШП"}
    bpshp = next(r for r in records if r["pib_raw"] == "ДРУГИЙ Другий Другий")
    assert bpshp["end_date"] is None  # відкритий період - "Кінець (виписка)" відсутня


def test_read_shp_family_periods_treatment_in_own_unit_is_lmr(monkeypatch, tmp_path):
    """Рішення користувача: "Назва госпіталя чи в/ч" з кодом
    власної в/ч (реально - "Медична рота військової частини ...") - "ЛМР",
    як у книзі ЦВС, незалежно від БЧС; інша в/ч чи госпіталь - як раніше;
    рядок з іншим БЧС - пропускається й далі."""
    monkeypatch.setattr(ar, "OWN_MILITARY_UNIT_CODES", frozenset({"0000"}))
    header = SHP_HEADER + ["Назва госпіталя чи в/ч"]
    path = write_book61(tmp_path / "book61.xlsm", {"ШП": (header, [
        [1, "П1", "матрос", "ПЕРШИЙ Перший Перший", "лік", date(2026, 7, 1), date(2026, 7, 10),
         "Медична рота військової частини А0000"],
        [2, "П1", "матрос", "ДРУГИЙ Другий Другий", "ЛП", date(2026, 7, 1), None, "Медична рота в/ч A 0000"],
        [3, "П1", "матрос", "ТРЕТІЙ Третій Третій", "лік", date(2026, 7, 1), None, "Медична рота в/ч А0001"],
        [4, "П1", "матрос", "ЧЕТВЕРТИЙ Четвертий Четвертий", "ЛП", date(2026, 7, 1), None, "Госпіталь"],
        [5, "П1", "матрос", "П'ЯТИЙ П'ятий П'ятий", "щось інше", date(2026, 7, 1), None, "в/ч А0000"],
    ])})

    records = ar.read_shp_family_periods(ar.load_addon_workbook(path))

    assert {r["pib_raw"]: r["status"] for r in records} == {
        "ПЕРШИЙ Перший Перший": "ЛМР", "ДРУГИЙ Другий Другий": "ЛМР",
        "ТРЕТІЙ Третій Третій": "ШП", "ЧЕТВЕРТИЙ Четвертий Четвертий": "БПШП",
    }


def test_read_shp_family_periods_treatment_after_captivity(monkeypatch, tmp_path):
    """Рішення користувача 23.12.2026: "після полону" в будь-якій колонці рядка
    (у реальній книзі - "Форма №001/о Дата, 300") - будь-який статус групи
    "book61: лікування після полону" й ознака after_captivity, навіть у
    закладі власної частини; рядок з іншим БЧС пропускається, як і раніше.
    Порожня група - статус за "БЧС", але ознака лишається."""
    from constants import ADDON_AFTER_CAPTIVITY_TREATMENT_STATUS as after_captivity

    monkeypatch.setattr(ar, "OWN_MILITARY_UNIT_CODES", frozenset({"0000"}))
    header = SHP_HEADER + ["Назва госпіталя чи в/ч", "Форма №001/о Дата, 300"]
    path = write_book61(tmp_path / "book61.xlsm", {"ШП": (header, [
        [1, "П1", "матрос", "ПЕРШИЙ Перший Перший", "ЛП", date(2026, 12, 16), None, "Госпіталь", "після полону"],
        [2, "П1", "матрос", "ДРУГИЙ Другий Другий", "лік", date(2026, 12, 16), None, "Медична рота в/ч А0000",
         "Після  полону"],
        [3, "П1", "матрос", "ТРЕТІЙ Третій Третій", "ЛП", date(2026, 12, 16), None, "Госпіталь", None],
        [4, "П1", "матрос", "ЧЕТВЕРТИЙ Четвертий Четвертий", "щось інше", date(2026, 12, 16), None, "Госпіталь",
         "після полону"],
    ])})

    def read():
        return {r["pib_raw"]: (r["status"], r.get("after_captivity", False))
                for r in ar.read_shp_family_periods(ar.load_addon_workbook(path))}

    assert read() == {
        "ПЕРШИЙ Перший Перший": (after_captivity, True),
        "ДРУГИЙ Другий Другий": (after_captivity, True),
        "ТРЕТІЙ Третій Третій": ("БПШП", False),
    }
    monkeypatch.setattr(ar, "ADDON_AFTER_CAPTIVITY_TREATMENT_STATUS", "")
    assert read()["ПЕРШИЙ Перший Перший"] == ("БПШП", True)


# --- read_vlk_periods / read_ppd_periods -------------------------------------

def test_read_vlk_periods(tmp_path):
    header = VLK_HEADER
    path = write_book61(tmp_path / "book61.xlsm", {"ВЛК": (header, [
        [1, "Підрозділ1", "матрос", "ПЕРШИЙ Перший Перший", "ВЛК", date(2026, 7, 1), date(2026, 7, 3)],
    ])})
    wb = ar.load_addon_workbook(path)

    records = ar.read_vlk_periods(wb)

    assert records == [{
        "pib_raw": "ПЕРШИЙ Перший Перший", "status": "ВЛК", "start_date": date(2026, 7, 1),
        "end_date": date(2026, 7, 3), "source_sheet": "ВЛК", "arrival_date": date(2026, 7, 3),
    }]


def test_read_ppd_periods(tmp_path):
    header = PPD_HEADER
    path = write_book61(tmp_path / "book61.xlsm", {"ППД": (header, [
        [1, "Підрозділ1", "матрос", "ПЕРШИЙ Перший Перший", "ППД", date(2026, 7, 1), None],
    ])})
    wb = ar.load_addon_workbook(path)

    records = ar.read_ppd_periods(wb)

    assert records == [{
        "pib_raw": "ПЕРШИЙ Перший Перший", "status": "ППД", "start_date": date(2026, 7, 1),
        "end_date": None, "source_sheet": "ППД", "arrival_date": None,
    }]


# --- read_alf2_order_periods / read_unmapped_alf2_people ---------------------


def test_read_alf2_order_periods_maps_known_statuses_and_skips_unknown(tmp_path):
    path = write_book61(tmp_path / "book61.xlsm", {"Алф2": (ALF2_HEADER, [
        [1, "ПЕРШИЙ Перший Перший", "звільнений", None, None, "Виключений із списків 31.10.2023"],
        [2, "ДРУГИЙ Другий Другий", "переведений в іншу в/ч", None, None, "Виключений із списків 01.11.2023"],
        [3, "ТРЕТІЙ Третій Третій", "переведений в середині бригади", None, None, "Виключений із списків 02.11.2023"],
        [4, "ЧЕТВЕРТИЙ Четвертий Четвертий", "полон", None, None, "Виключений із списків 03.11.2023"],
        [5, "ДЕСЯТИЙ Десятий Десятий", "самостріл", None, None, "Виключений із списків 04.11.2023"],
        [6, "ШОСТИЙ Шостий Шостий", "звільнений", None, None, "немає дати тут взагалі"],
    ])})
    wb = ar.load_addon_workbook(path)

    records = ar.read_alf2_order_periods(wb)

    by_pib = {r["pib_raw"]: r for r in records}
    assert by_pib["ПЕРШИЙ Перший Перший"]["status"] == "Звіль"
    # Рішення користувача: замість "ПРВД" - два статуси: інша в/ч - ПРВДВЧ, бригада - ПРВДБ.
    assert by_pib["ДРУГИЙ Другий Другий"]["status"] == "ПРВДВЧ"
    assert by_pib["ТРЕТІЙ Третій Третій"]["status"] == "ПРВДБ"
    assert by_pib["ЧЕТВЕРТИЙ Четвертий Четвертий"]["status"] == "полон"
    assert "ДЕСЯТИЙ Десятий Десятий" not in by_pib  # самостріл - не зіставлено з жодним статусом
    assert "ШОСТИЙ Шостий Шостий" not in by_pib  # без дати в тексті наказу
    assert by_pib["ПЕРШИЙ Перший Перший"]["start_date"] == date(2023, 10, 31)
    assert by_pib["ПЕРШИЙ Перший Перший"]["end_date"] is None


@pytest.mark.parametrize("alf2_status, oblik_status", [
    ("переведений в середині бригади", "ПРВДБ"),
    ("переведений в іншу в/ч", "ПРВДВЧ"),
    ("звільнений", "Звіль"),
])
def test_read_alf2_order_periods_takes_a_real_date_cell(tmp_path, alf2_status, oblik_status):
    """Реальний випадок: "переведений в середині бригади", а в колонці наказу
    не текст, а дата Excel 31.10.2026. Рядок мовчки випадав, і звірка писала
    "немає запису на аркуші Алф2". Дата в "з" тут не початок статусу."""
    path = write_book61(tmp_path / "book61.xlsm", {"Алф2": (ALF2_HEADER, [
        [1, "ПЕРШИЙ Перший Перший", alf2_status, date(2026, 9, 11), None, datetime(2026, 10, 31)],
    ])})

    records = ar.read_alf2_order_periods(ar.load_addon_workbook(path))

    assert [(r["status"], r["start_date"], r["end_date"]) for r in records] == [(oblik_status, date(2026, 10, 31), None)]


def test_read_alf2_event_without_a_from_date_takes_a_real_order_date(tmp_path):
    path = write_book61(tmp_path / "book61.xlsm", {"Алф2": (ALF2_HEADER, [
        [1, "ПЕРШИЙ Перший Перший", "безвісті", None, None, datetime(2026, 10, 31)],
    ])})

    records = ar.read_alf2_order_periods(ar.load_addon_workbook(path))

    assert [(r["status"], r["start_date"]) for r in records] == [("БЗ", date(2026, 10, 31))]


def test_read_alf2_event_statuses_start_on_the_from_date(tmp_path):
    """Рішення користувача (реальний випадок: люди з "БЗ" у
    Табелі є лише на Алф2): "безвісті" - БЗ, "загибель" - БЗ або Загиб (без
    свідоцтва), "полон" - полон; початок - колонка "з" (наказ здебільшого
    порожній), немає - дата наказу; кінець - "по", якщо є."""
    path = write_book61(tmp_path / "book61.xlsm", {"Алф2": (ALF2_HEADER, [
        [1, "ПЕРШИЙ Перший Перший", "безвісті", date(2024, 8, 1), None, None],
        [2, "ДРУГИЙ Другий Другий", "загибель", date(2024, 7, 5), None, "Наказ про виключення із списків №1 від 26.07.2024"],
        [3, "ТРЕТІЙ Третій Третій", "полон", date(2024, 8, 13), date(2026, 10, 5), None],
        [4, "ЧЕТВЕРТИЙ Четвертий Четвертий", "безвісті", None, None, "Виключений із списків 03.11.2023"],
        [5, "П'ЯТИЙ П'ятий П'ятий", "безвісті", None, None, None],
    ])})

    records = ar.read_alf2_order_periods(ar.load_addon_workbook(path))

    assert [(r["pib_raw"], r["status"], r["start_date"], r["end_date"]) for r in records] == [
        ("ПЕРШИЙ Перший Перший", "БЗ", date(2024, 8, 1), None),
        ("ДРУГИЙ Другий Другий", "БЗ/Загиб", date(2024, 7, 5), None),  # без свідоцтва - і БЗ
        ("ТРЕТІЙ Третій Третій", "полон", date(2024, 8, 13), date(2026, 10, 5)),
        ("ЧЕТВЕРТИЙ Четвертий Четвертий", "БЗ", date(2023, 11, 3), None),
    ]


def test_read_unmapped_alf2_people_finds_only_samostril(tmp_path):
    path = write_book61(tmp_path / "book61.xlsm", {"Алф2": (ALF2_HEADER, [
        [1, "ПЕРШИЙ Перший Перший", "звільнений", None, None, "Виключений із списків 31.10.2023"],
        [2, "ДРУГИЙ Другий Другий", "самостріл", None, None, None],
    ])})
    wb = ar.load_addon_workbook(path)

    people = ar.read_unmapped_alf2_people(wb)

    assert people == [{"pib_raw": "ДРУГИЙ Другий Другий", "alf2_status": "самостріл"}]


# --- read_szch_to_rozp_periods -----------------------------------------------


def test_read_szch_to_rozp_periods_ends_szch_the_day_before_the_return_date(tmp_path):
    """Реальний випадок, підтверджений користувачем: СЗЧ 28.02.2026,
    "Дата повернення з СЗЧ" 01.03.2026 - СЗЧ лише 28.02 (раніше - відкритий
    період аж у жовтень); без дати повернення - відкритий."""
    path = write_book61(tmp_path / "book61.xlsm", {
        "СЗЧ": (SZCH_HEADER, [
            [1, "Підрозділ1", "матрос", "ПЕРШИЙ Перший Перший", "СЗЧ", date(2026, 2, 28), date(2026, 3, 1)],
            [2, "Підрозділ1", "матрос", "ДРУГИЙ Другий Другий", "СЗЧ", date(2026, 10, 6), None],
        ]),
        "Алф2": (ALF2_HEADER, []),
    })
    wb = ar.load_addon_workbook(path)

    records = ar.read_szch_to_rozp_periods(wb)
    by_pib = {r["pib_raw"]: r for r in records if r["status"] == "СЗЧ"}

    assert by_pib["ПЕРШИЙ Перший Перший"]["end_date"] == date(2026, 2, 28)
    assert by_pib["ДРУГИЙ Другий Другий"]["end_date"] is None
    assert [(r["pib_raw"], r["start_date"]) for r in records if r["status"] == "Повер"] == [
        ("ПЕРШИЙ Перший Перший", date(2026, 3, 1)),
    ]


def test_read_szch_to_rozp_periods_adds_rozp_only_when_alf2_has_an_order_date(tmp_path):
    """Реальний випадок (map рядки 2+5): "СЗЧ" - завжди відкритий період;
    "Розп" - ДРУГИЙ, окремий запис, лише якщо ТА САМА людина ТЕЖ має
    рядок на Алф2 з непорожньою датою наказу."""
    path = write_book61(tmp_path / "book61.xlsm", {
        "СЗЧ": (SZCH_HEADER, [
            [1, "Підрозділ1", "матрос", "ПЕРШИЙ Перший Перший", "СЗЧ", date(2026, 7, 1)],
            [2, "Підрозділ1", "матрос", "ДРУГИЙ Другий Другий", "СЗЧ", date(2026, 7, 5)],
        ]),
        "Алф2": (ALF2_HEADER, [
            [1, "ПЕРШИЙ Перший Перший", "СЗЧ", None, None, "Виключений із списків 10.07.2026"],
        ]),
    })
    wb = ar.load_addon_workbook(path)

    records = ar.read_szch_to_rozp_periods(wb)

    by_pib_and_sheet = {(r["pib_raw"], r["source_sheet"]): r for r in records}
    assert by_pib_and_sheet[("ПЕРШИЙ Перший Перший", "СЗЧ")]["status"] == "СЗЧ"
    assert by_pib_and_sheet[("ПЕРШИЙ Перший Перший", "Алф2 (Розп)")]["status"] == "Розп"
    assert by_pib_and_sheet[("ПЕРШИЙ Перший Перший", "Алф2 (Розп)")]["start_date"] == date(2026, 7, 10)
    assert ("ДРУГИЙ Другий Другий", "Алф2 (Розп)") not in by_pib_and_sheet  # немає рядка на Алф2 взагалі


def test_read_szch_to_rozp_periods_takes_a_real_order_date_cell(tmp_path):
    path = write_book61(tmp_path / "book61.xlsm", {
        "СЗЧ": (SZCH_HEADER, [[1, "Підрозділ1", "матрос", "ПЕРШИЙ Перший Перший", "СЗЧ", date(2026, 7, 1)]]),
        "Алф2": (ALF2_HEADER, [[1, "ПЕРШИЙ Перший Перший", "СЗЧ", None, None, datetime(2026, 7, 10)]]),
    })

    records = ar.read_szch_to_rozp_periods(ar.load_addon_workbook(path))

    assert [(r["status"], r["start_date"]) for r in records] == [("СЗЧ", date(2026, 7, 1)), ("Розп", date(2026, 7, 10))]


# --- read_vtraty_periods ------------------------------------------------------


def test_read_vtraty_periods_maps_bchs_to_status(tmp_path):
    path = write_book61(tmp_path / "book61.xlsm", {"Втрати": (VTRATY_HEADER, [
        [1, "Підрозділ1", "матрос", "ПЕРШИЙ Перший Перший", "загибель", date(2026, 7, 1)],
        [2, "Підрозділ1", "матрос", "ДРУГИЙ Другий Другий", "смерть", date(2026, 7, 2)],
        [3, "Підрозділ1", "матрос", "ТРЕТІЙ Третій Третій", "безвісті", date(2026, 7, 3)],
        [4, "Підрозділ1", "матрос", "ЧЕТВЕРТИЙ Четвертий Четвертий", "полон", date(2026, 7, 4)],
    ])})
    wb = ar.load_addon_workbook(path)

    records = ar.read_vtraty_periods(wb)

    statuses = {r["pib_raw"]: r["status"] for r in records}
    assert statuses == {
        "ПЕРШИЙ Перший Перший": "Загиб",
        "ДРУГИЙ Другий Другий": "Смерть",
        "ТРЕТІЙ Третій Третій": "БЗ",
        "ЧЕТВЕРТИЙ Четвертий Четвертий": "полон",
    }
    assert all(r["end_date"] is None for r in records)


_LOSS_EVENT = date(2024, 8, 5)


@pytest.mark.parametrize("bchs, status_change, expected", [
    ("полон", "з безвісті 24.11.2026",
     [("БЗ", _LOSS_EVENT, date(2026, 11, 23)), ("полон", date(2026, 11, 24), None)]),
    ("загибель", "з безвісті 10.11.2026",
     [("БЗ", _LOSS_EVENT, date(2026, 11, 9)), ("Загиб", date(2026, 11, 10), None)]),
    ("загибель", "з полону 10.11.2026",
     [("полон", _LOSS_EVENT, date(2026, 11, 9)), ("Загиб", date(2026, 11, 10), None)]),
    ("полон", "з безвісті з 24.11.2026",
     [("БЗ", _LOSS_EVENT, date(2026, 11, 23)), ("полон", date(2026, 11, 24), None)]),
    ("безвісті", "з РВЗ 05.08.2024", [("БЗ", _LOSS_EVENT, None)]),
    ("смерть", "з СЗЧ 06.08.2024", [("Смерть", date(2024, 8, 6), None)]),
    ("полон", datetime(2026, 11, 24), [("полон", date(2026, 11, 24), None)]),
    ("полон", "з безвісті 01.08.2024", [("полон", _LOSS_EVENT, None)]),
    ("полон", "з безвісті", [("полон", _LOSS_EVENT, None)]),
    ("полон", None, [("полон", _LOSS_EVENT, None)]),
], ids=["missing-then-captured", "missing-then-killed", "captured-then-killed", "extra-words",
        "change-on-the-event-day", "previous-status-is-not-a-loss", "change-date-cell",
        "change-before-the-event", "change-without-a-date", "no-change"])
def test_read_vtraty_periods_follows_the_status_change(tmp_path, bchs, status_change, expected):
    """Рішення користувача (реальний випадок: "полон", "Дата події"
    05.08.2024, "Дата зміни статусу" "з безвісті 24.11.2026"): статус "БЧС" -
    з дати зміни, а до неї від "Дата події" - попередній, якщо це теж втрата.
    "з РВЗ", "з СЗЧ" ведуть власні аркуші - лише статус "БЧС" з дати зміни.
    Дата зміни, раніша за подію, чи її відсутність - статус "БЧС" з "Дата
    події", як і раніше."""
    path = write_book61(tmp_path / "book61.xlsm", {"Втрати": (VTRATY_STATUS_CHANGE_HEADER, [
        [1, "Підрозділ1", "матрос", "ПЕРШИЙ Перший Перший", bchs, _LOSS_EVENT, status_change],
    ])})

    records = ar.read_vtraty_periods(ar.load_addon_workbook(path))

    assert [(r["status"], r["start_date"], r["end_date"]) for r in records] == expected
    assert {r["source_sheet"] for r in records} == {"Втрати"}


def test_losses_of_people_on_the_vtraty_sheet_come_only_from_it(tmp_path):
    """Реальний випадок: Алф2 "полон з 05.08.2024", а "Втрати" - безвісті з
    05.08.2024 і полон лише з 24.11.2026: запис Алф2 вимагав би полон і до
    24.11. БЗ/Загиб/полон з Алф2 людини, якої на "Втрати" немає, та інші
    статуси Алф2 лишаються."""
    path = write_full_book61(tmp_path / "book61.xlsm", {
        "Алф2": [
            [1, "ПЕРШИЙ Перший Перший", "полон", _LOSS_EVENT, None, None],
            [2, "ДРУГИЙ Другий Другий", "безвісті", _LOSS_EVENT, None, None],
            [3, "ТРЕТІЙ Третій Третій", "звільнений", None, None, "Виключений із списків 01.07.2026"],
        ],
        "Втрати": [
            [1, "Підрозділ1", "матрос", "ПЕРШИЙ Перший Перший", "полон", _LOSS_EVENT, "з безвісті 24.11.2026"],
            [2, "Підрозділ1", "матрос", "ТРЕТІЙ Третій Третій", "смерть", date(2026, 8, 1), None],
        ],
    })

    records = ar.read_all_period_records(ar.load_addon_workbook(path), "book61")

    assert sorted((r["pib_raw"].split()[0], r["source_sheet"], r["status"], r["start_date"]) for r in records) == [
        ("ДРУГИЙ", "Алф2", "БЗ", _LOSS_EVENT),
        ("ПЕРШИЙ", "Втрати", "БЗ", _LOSS_EVENT),
        ("ПЕРШИЙ", "Втрати", "полон", date(2026, 11, 24)),
        ("ТРЕТІЙ", "Алф2", "Звіль", date(2026, 7, 1)),
        ("ТРЕТІЙ", "Втрати", "Смерть", date(2026, 8, 1)),
    ]


# --- read_rrez_tvo_periods ------------------------------------------------------


def _steps(records):
    return [(r["status"], r["start_date"], r["end_date"]) for r in records]


def test_read_rrez_tvo_periods_builds_the_arrival_sequence(tmp_path):
    """Рішення користувача (реальний випадок): ТВО 22.09,
    зарахування в списки 05.10, прийом посади 07.10 - "РРез" до 04.10,
    "ППД" 05.10-06.10 (у день зарахування - лише ППД), 07.10 - будь-який
    статус."""
    path = write_book61(tmp_path / "book61.xlsm", {"Прибулі у ВД": (RREZ_HEADER, [
        [1, "idx1", "Підрозділ1", "Посада1", "матрос", "ПЕРШИЙ Перший Перший",
         date(2026, 9, 22), date(2026, 10, 5), date(2026, 10, 7)],
    ])})
    wb = ar.load_addon_workbook(path)

    records = ar.read_rrez_tvo_periods(wb)

    assert _steps(records) == [
        ("РРез", date(2026, 9, 22), date(2026, 10, 4)),
        ("ППД", date(2026, 10, 5), date(2026, 10, 6)),
        (ar.ANY_STATUS, date(2026, 10, 7), date(2026, 10, 7)),
    ]
    assert {r["source_sheet"] for r in records} == {"Прибулі у ВД"}


def test_read_rrez_tvo_periods_handles_enrollment_and_position_on_the_same_day(tmp_path):
    """Реальні випадки: зарахування = прийом посади (і навіть = ТВО) - "РРез"
    до дня перед ним, а в сам день - і "ППД", і будь-який статус (у
    content/addon_mismatch_checker.py пізніший "будь-який" перекриває)."""
    path = write_book61(tmp_path / "book61.xlsm", {"Прибулі у ВД": (RREZ_HEADER, [
        [1, "idx1", "Підрозділ1", "Посада1", "матрос", "ПЕРШИЙ Перший Перший",
         date(2026, 9, 26), date(2026, 10, 9), date(2026, 10, 9)],
        [2, "idx2", "Підрозділ1", "Посада1", "матрос", "ДРУГИЙ Другий Другий",
         date(2026, 10, 8), date(2026, 10, 8), date(2026, 10, 8)],
    ])})
    wb = ar.load_addon_workbook(path)

    records = ar.read_rrez_tvo_periods(wb)

    assert _steps([r for r in records if r["pib_raw"].startswith("ПЕРШИЙ")]) == [
        ("РРез", date(2026, 9, 26), date(2026, 10, 8)),
        ("ППД", date(2026, 10, 9), date(2026, 10, 9)),
        (ar.ANY_STATUS, date(2026, 10, 9), date(2026, 10, 9)),
    ]
    assert _steps([r for r in records if r["pib_raw"].startswith("ДРУГИЙ")]) == [
        ("ППД", date(2026, 10, 8), date(2026, 10, 8)),
        (ar.ANY_STATUS, date(2026, 10, 8), date(2026, 10, 8)),
    ]


def test_read_rrez_tvo_periods_without_an_enrollment_date_keeps_rrez_until_the_position(tmp_path):
    path = write_book61(tmp_path / "book61.xlsm", {"Прибулі у ВД": (RREZ_HEADER, [
        [1, "idx1", "Підрозділ1", "Посада1", "матрос", "ПЕРШИЙ Перший Перший",
         date(2026, 9, 22), None, date(2026, 10, 7)],
    ])})
    wb = ar.load_addon_workbook(path)

    assert _steps(ar.read_rrez_tvo_periods(wb)) == [
        ("РРез", date(2026, 9, 22), date(2026, 10, 6)),
        (ar.ANY_STATUS, date(2026, 10, 7), date(2026, 10, 7)),
    ]


def test_read_rrez_tvo_periods_without_an_accepted_position_leaves_the_last_step_open(tmp_path):
    """Рішення користувача (реальний випадок): ТВО 07.10, зарахування 10.10,
    "Дата прийому посади" ще не встановлена (порожня, 0 - openpyxl читає
    00:00, чи заглушка 01.01.1990) - "РРез" 07.10-09.10 і відкритий "ППД" з
    10.10. Без зарахування - відкритий "РРез"."""
    path = write_book61(tmp_path / "book61.xlsm", {"Прибулі у ВД": (RREZ_HEADER, [
        [1, "idx1", "Підрозділ1", "Посада1", "матрос", "ПЕРШИЙ Перший Перший",
         date(2026, 10, 7), date(2026, 10, 10), None],
        [2, "idx2", "Підрозділ1", "Посада1", "матрос", "ДРУГИЙ Другий Другий",
         date(2026, 10, 7), date(2026, 10, 10), time(0, 0)],
        [3, "idx3", "Підрозділ1", "Посада1", "матрос", "ТРЕТІЙ Третій Третій",
         date(2026, 10, 7), date(2026, 10, 10), date(1990, 1, 1)],
        [4, "idx4", "Підрозділ1", "Посада1", "матрос", "ЧЕТВЕРТИЙ Четвертий Четвертий",
         date(2026, 10, 7), None, None],
    ])})

    records = ar.read_rrez_tvo_periods(ar.load_addon_workbook(path))

    open_ppd = [("РРез", date(2026, 10, 7), date(2026, 10, 9)), ("ППД", date(2026, 10, 10), None)]
    for name in ("ПЕРШИЙ", "ДРУГИЙ", "ТРЕТІЙ"):
        assert _steps([r for r in records if r["pib_raw"].startswith(name)]) == open_ppd
    assert _steps([r for r in records if r["pib_raw"].startswith("ЧЕТВЕРТИЙ")]) == [
        ("РРез", date(2026, 10, 7), None),
    ]


_ALF1_HEADER = ["Індексація", "П.І.Б", "СТАТУС", "Дата наказу призначення на посаду"]


def test_alf2_record_ends_the_day_before_a_later_alf1_appointment(tmp_path):
    """Рішення користувача (реальний випадок: на Алф2 "переведений в іншу
    в/ч" з наказу 22.05.2026 - навчання на офіцера, на Алф1 - РВЗ з наказом
    про призначення 23.10.2026): актуальний найпізніший запис, тож ПРВДВЧ
    закінчується 22.10.2026, а не тягнеться до сьогодні. Призначення до
    початку запису Алф2 (людина потім вибула) його не змінює."""
    sheets = {name: (header, []) for name, header in ALL_SHEET_HEADERS.items()}
    sheets["Алф2"] = (ALF2_HEADER, [
        [1, "ПЕРШИЙ Перший Перший", "переведений в іншу в/ч", date(2026, 5, 10), date(2026, 10, 24),
         datetime(2026, 5, 22)],
        [2, "ДРУГИЙ Другий Другий", "переведений в іншу в/ч", None, None, datetime(2026, 5, 22)],
    ])
    sheets["Алф1"] = (_ALF1_HEADER, [
        ["x1", "ПЕРШИЙ Перший Перший", "РВЗ", datetime(2026, 10, 23)],
        ["x2", "ДРУГИЙ Другий Другий", "РВЗ", datetime(2025, 3, 1)],
    ])
    path = write_book61(tmp_path / "book61.xlsm", sheets)

    records = ar.read_all_period_records(ar.load_addon_workbook(path), "book61")

    assert [(r["pib_raw"], r["status"], r["start_date"], r["end_date"]) for r in records] == [
        ("ПЕРШИЙ Перший Перший", "ПРВДВЧ", date(2026, 5, 22), date(2026, 10, 22)),
        ("ДРУГИЙ Другий Другий", "ПРВДВЧ", date(2026, 5, 22), None),
    ]


_ALF1_BZVP_HEADER = ["Індексація", "П.І.Б", "СТАТУС", "БЗВП"]


def test_alf1_people_without_bzvp(tmp_path):
    """Рішення користувача: у колонці "БЗВП" має бути запис. Немає - якщо
    порожньо (чи лише "-"), "Немає" чи "потребує"; "не потребує", "офіцер",
    дати й місце БЗВП - запис є (реальні значення). Людина один раз, а хоч
    один її рядок із записом - запис є."""
    path = write_book61(tmp_path / "book61.xlsm", {"Алф1": (_ALF1_BZVP_HEADER, [
        ["x1", "ПЕРШИЙ Перший Перший", "РВЗ", None],
        ["x2", "ДРУГИЙ Другий Другий", "РВЗ", "Немає"],
        ["x3", "ТРЕТІЙ Третій Третій", "РВЗ", "потребує"],
        ["x4", "ЧЕТВЕРТИЙ Четвертий Четвертий", "РВЗ", "не потребує"],
        ["x5", "П'ЯТИЙ П'ятий П'ятий", "РВЗ", "офіцер"],
        ["x6", "ШОСТИЙ Шостий Шостий", "РВЗ", "09.10.2023-11.11.2023 при в/ч А0000"],
        ["x7", "СЬОМИЙ Сьомий Сьомий", "РВЗ", " - "],
        ["x8", "ВОСЬМИЙ Восьмий Восьмий", "ВД", "Немає"],
        ["x9", "ВОСЬМИЙ Восьмий Восьмий", "РВЗ", "Присутнє"],
        ["x10", "ДЕВ'ЯТИЙ Дев'ятий Дев'ятий", "ППД", "немає"],
        ["x11", "ДЕВ'ЯТИЙ Дев'ятий Дев'ятий", "РВЗ", None],
    ])})

    people = ar.read_alf1_people_without_bzvp(ar.load_addon_workbook(path))

    assert [(person["pib_raw"].split()[0], person["bzvp"]) for person in people] == [
        ("ПЕРШИЙ", None), ("ДРУГИЙ", "Немає"), ("ТРЕТІЙ", "потребує"), ("СЬОМИЙ", " - "), ("ДЕВ'ЯТИЙ", "немає"),
    ]


def test_alf1_ranks_are_read_from_the_rank_column(tmp_path):
    """"Звання", а не "Звання за штатом"; рядок без ПІБ пропускається, без
    колонки чи аркуша - нічого."""
    header = ["Індексація", "Звання", "П.І.Б", "Звання за штатом"]
    path = write_book61(tmp_path / "book61.xlsm", {"Алф1": (header, [
        ["x1", "сержант", "ПЕРШИЙ Перший Перший", "старший сержант"],
        ["x2", None, "ДРУГИЙ Другий Другий", "матрос"],
        ["x3", "матрос", None, "матрос"],
    ])})
    no_column = write_book61(tmp_path / "no_column.xlsm", {"Алф1": (_ALF1_BZVP_HEADER, [
        ["x1", "ПЕРШИЙ Перший Перший", "РВЗ", None],
    ])})

    assert ar.read_alf1_ranks(ar.load_addon_workbook(path)) == [
        {"pib_raw": "ПЕРШИЙ Перший Перший", "rank": "сержант"},
        {"pib_raw": "ДРУГИЙ Другий Другий", "rank": None},
    ]
    assert ar.read_alf1_ranks(ar.load_addon_workbook(no_column)) == []
    no_sheet = write_book61(tmp_path / "no_sheet.xlsm", {"Алф2": (ALF2_HEADER, [])})
    assert ar.read_alf1_ranks(ar.load_addon_workbook(no_sheet)) == []


def test_alf1_positions_are_read_from_the_short_position_column(tmp_path):
    """"Посада" (так її пише ПОСАДА в ОБЛІК), а не "Повна посада" з
    відділенням, взводом і в/ч; рядок без ПІБ пропускається, без колонки чи
    аркуша - нічого."""
    header = ["Індексація", "Звання", "П.І.Б", "Підрозділ", "Повна посада", "Категорія", "Посада"]
    path = write_book61(tmp_path / "book61.xlsm", {"Алф1": (header, [
        ["x1", "сержант", "ПЕРШИЙ Перший Перший", "1 рота", "Стрілець 1 відділення 1 взводу", "с-ти", "Стрілець"],
        ["x2", "матрос", "ДРУГИЙ Другий Другий", "1 рота", None, None, None],
        ["x3", "матрос", None, "1 рота", "Водій 1 взводу", "с-ти", "Водій"],
    ])})
    no_column = write_book61(tmp_path / "no_column.xlsm", {"Алф1": (["Індексація", "Звання", "П.І.Б"], [
        ["x1", "сержант", "ПЕРШИЙ Перший Перший"],
    ])})

    assert ar.read_alf1_positions(ar.load_addon_workbook(path)) == [
        {"pib_raw": "ПЕРШИЙ Перший Перший", "position": "Стрілець"},
        {"pib_raw": "ДРУГИЙ Другий Другий", "position": None},
    ]
    assert ar.read_alf1_positions(ar.load_addon_workbook(no_column)) == []


def test_alf1_rows_of_people_who_have_not_taken_a_position_are_not_checked(tmp_path):
    """Рішення користувача: рядок Алф1, де є "не прийняв посаду" (у будь-якій
    клітинці, регістр не важить; реально - у "Підрозділ"), у звірку посад не
    йде - а звання такої людини звіряється як завжди. Інший рядок тієї самої
    людини з посадою - звіряється."""
    header = ["Індексація", "Звання", "П.І.Б", "Підрозділ", "Посада", "Примітка"]
    path = write_book61(tmp_path / "book61.xlsm", {"Алф1": (header, [
        ["x1", "сержант", "ПЕРШИЙ Перший Перший", "Не прийняв посаду", None, None],
        ["x2", "матрос", "ДРУГИЙ Другий Другий", "1 рота", None, "ще  НЕ ПРИЙНЯЛА посаду"],
        ["x3", "матрос", "ТРЕТІЙ Третій Третій", "Не прийняв посаду", None, None],
        ["x4", "матрос", "ТРЕТІЙ Третій Третій", "1 рота", "Водій", None],
        ["x5", "матрос", "ЧЕТВЕРТИЙ Четвертий Четвертий", "1 рота", None, None],
    ])})
    wb = ar.load_addon_workbook(path)

    assert ar.read_alf1_positions(wb) == [
        {"pib_raw": "ТРЕТІЙ Третій Третій", "position": "Водій"},
        {"pib_raw": "ЧЕТВЕРТИЙ Четвертий Четвертий", "position": None},
    ]
    assert [person["pib_raw"].split()[0] for person in ar.read_alf1_ranks(wb)] == [
        "ПЕРШИЙ", "ДРУГИЙ", "ТРЕТІЙ", "ТРЕТІЙ", "ЧЕТВЕРТИЙ",
    ]


def test_alf1_without_a_bzvp_column_or_sheet_gives_no_one(tmp_path):
    no_column = write_book61(tmp_path / "no_column.xlsm", {"Алф1": (_ALF1_HEADER, [
        ["x1", "ПЕРШИЙ Перший Перший", "РВЗ", None],
    ])})
    no_sheet = write_book61(tmp_path / "no_sheet.xlsm", {"Алф2": (ALF2_HEADER, [])})

    assert ar.read_alf1_people_without_bzvp(ar.load_addon_workbook(no_column)) == []
    assert ar.read_alf1_people_without_bzvp(ar.load_addon_workbook(no_sheet)) == []


def test_read_all_period_records_aggregates_every_family(tmp_path):
    path = write_book61(tmp_path / "book61.xlsm", {
        "ВП": (VP_HEADER, [[1, "Р", "матрос", "ПЕРШИЙ Перший Перший", "від", date(2026, 7, 1), None, date(2026, 7, 5), "Перша частина щорічної відпустки"]]),
        "ВД": (VD_HEADER, [[1, "Р", "матрос", "ДРУГИЙ Другий Другий", "вдр", date(2026, 7, 1), None, date(2026, 7, 5), "10"]]),
        "ШП": (SHP_HEADER, [[1, "Р", "матрос", "ТРЕТІЙ Третій Третій", "лік", date(2026, 7, 1), date(2026, 7, 5)]]),
        "ВЛК": (VLK_HEADER,
                [[1, "Р", "матрос", "ЧЕТВЕРТИЙ Четвертий Четвертий", "ВЛК", date(2026, 7, 1), date(2026, 7, 5)]]),
        "ППД": (PPD_HEADER,
                [[1, "Р", "матрос", "ДЕСЯТИЙ Десятий Десятий", "ППД", date(2026, 7, 1), None]]),
        "Алф2": (ALF2_HEADER, [[1, "ШОСТИЙ Шостий Шостий", "звільнений", None, None, "Виключений із списків 01.07.2026"]]),
        "СЗЧ": (SZCH_HEADER, [[1, "Р", "матрос", "СЬОМИЙ Сьомий Сьомий", "СЗЧ", date(2026, 7, 1)]]),
        "Втрати": (VTRATY_HEADER, [[1, "Р", "матрос", "ВОСЬМИЙ Восьмий Восьмий", "загибель", date(2026, 7, 1)]]),
        "Прибулі у ВД": (RREZ_HEADER, [
            [1, "idx1", "Р", "Посада1", "матрос", "ОДИНАДЦЯТИЙ Одинадцятий Одинадцятий",
             date(2026, 7, 1), date(2026, 7, 5), date(2026, 7, 10)],
        ]),
    })
    wb = ar.load_addon_workbook(path)

    records = ar.read_all_period_records(wb, "book61")

    assert {r["source_file"] for r in records} == {"book61"}

    pib_raws = {r["pib_raw"] for r in records}
    assert pib_raws == {
        "ПЕРШИЙ Перший Перший", "ДРУГИЙ Другий Другий", "ТРЕТІЙ Третій Третій", "ЧЕТВЕРТИЙ Четвертий Четвертий",
        "ДЕСЯТИЙ Десятий Десятий", "ШОСТИЙ Шостий Шостий", "СЬОМИЙ Сьомий Сьомий", "ВОСЬМИЙ Восьмий Восьмий",
        "ОДИНАДЦЯТИЙ Одинадцятий Одинадцятий",
    }


def test_szch_continues_after_a_move_to_another_units_assignment(tmp_path):
    """Рішення користувача (реальний випадок: "у вдр з 29.07.2026",
    примітка "Повернувся у в/ч ..." іншої частини): для нашої частини СЗЧ
    триває, поки немає Розп чи виключення зі списків; загибель і звичайна
    дата повернення - і далі кінець (за день до дати), а звичайна дата
    повернення без приміток - ще й "Повер" з неї."""
    path = write_book61(tmp_path / "book61.xlsm", {
        "СЗЧ": (SZCH_HEADER, [
            [1, "П1", "матрос", "ПЕРШИЙ Перший Перший", "СЗЧ", date(2026, 7, 23), "у вдр з 29.07.2026"],
            [2, "П1", "матрос", "ДРУГИЙ Другий Другий", "СЗЧ", date(2026, 7, 23), "у загибель 01.08.2026"],
            [3, "П1", "матрос", "ТРЕТІЙ Третій Третій", "СЗЧ", date(2026, 7, 23), date(2026, 7, 29)],
        ]),
        "Алф2": (ALF2_HEADER, []),
    })

    records = ar.read_szch_to_rozp_periods(ar.load_addon_workbook(path))

    assert [(r["pib_raw"], r["status"], r["end_date"]) for r in records] == [
        ("ПЕРШИЙ Перший Перший", "СЗЧ", None),
        ("ДРУГИЙ Другий Другий", "СЗЧ", date(2026, 7, 31)),
        ("ТРЕТІЙ Третій Третій", "СЗЧ", date(2026, 7, 28)),
        ("ТРЕТІЙ Третій Третій", "Повер", None),
    ]


def test_szch_return_date_without_another_unit_in_the_notes_is_a_return_to_us(monkeypatch, tmp_path):
    """Реальний випадок: "Дата повернення з СЗЧ" 30.11.2026, приміток немає, у
    Табелі 30.11 "Повер" - а звіт писав "немає запису на аркуші СЗЧ". Сама дата
    повернення - "Повер" з неї, якщо примітки не називають іншої в/ч (тоді
    людина повернулась не до нас); текст замість дати ("у загибель з ...") -
    не повернення."""
    monkeypatch.setattr(ar, "OWN_MILITARY_UNIT_CODES", frozenset({"0000"}))
    header = SZCH_HEADER + ["Куди повернувся з СЗЧ", "Примітка"]
    event, returned = date(2026, 11, 28), date(2026, 11, 30)
    path = write_book61(tmp_path / "book61.xlsm", {
        "СЗЧ": (header, [
            [1, "П1", "матрос", "ПЕРШИЙ Перший Перший", "СЗЧ", event, returned, None, None],
            [2, "П1", "матрос", "ДРУГИЙ Другий Другий", "СЗЧ", event, returned, "Повернувся з СЗЧ в н.п. Місто", None],
            [3, "П1", "матрос", "ТРЕТІЙ Третій Третій", "СЗЧ", event, returned, 'Прибув в в/ч А0001 "Батальйон"', None],
            [4, "П1", "матрос", "ЧЕТВЕРТИЙ Четвертий Четвертий", "СЗЧ", event, "30.11.2026", None, "Відряджений до в/ч А0002"],
            [5, "П1", "матрос", "П'ЯТИЙ П'ятий П'ятий", "СЗЧ", event, "у загибель з 30.11.2026", None, None],
        ]),
        "Алф2": (ALF2_HEADER, []),
    })

    records = ar.read_szch_to_rozp_periods(ar.load_addon_workbook(path))

    assert [(r["pib_raw"].split()[0], r["start_date"]) for r in records if r["status"] == "Повер"] == [
        ("ПЕРШИЙ", returned), ("ДРУГИЙ", returned),
    ]
    assert {r["end_date"] for r in records if r["status"] == "СЗЧ"} == {date(2026, 11, 29)}


def test_szch_return_to_the_own_unit_is_followed_by_returned_status(monkeypatch, tmp_path):
    """Рішення користувача: "Примітка" / "Куди повернувся з СЗЧ"
    про повернення у ВЛАСНУ в/ч - з дати повернення "Повер" (СЗЧ - до дня
    перед нею); дата - з "Дата повернення з СЗЧ" (і "у вдр з <дата>") чи з
    самої примітки. Повернення в іншу в/ч - СЗЧ триває; код власної в/ч без
    слова повернення (реальний випадок: "перевели з ... відразу втік") - не
    повернення."""
    monkeypatch.setattr(ar, "OWN_MILITARY_UNIT_CODES", frozenset({"0000"}))
    header = SZCH_HEADER + ["Куди повернувся з СЗЧ", "Примітка"]
    event = date(2026, 7, 23)
    path = write_book61(tmp_path / "book61.xlsm", {
        "СЗЧ": (header, [
            [1, "П1", "матрос", "ПЕРШИЙ Перший Перший", "СЗЧ", event, date(2026, 8, 10), None, "Повернувся у в/ч А0000"],
            [2, "П1", "матрос", "ДРУГИЙ Другий Другий", "СЗЧ", event, "у вдр з 29.07.2026", "Прибув в в/ч A0000", None],
            [3, "П1", "матрос", "ТРЕТІЙ Третій Третій", "СЗЧ", event, None, None, "Повернувся в А0000 15.08.2026"],
            [4, "П1", "матрос", "ЧЕТВЕРТИЙ Четвертий Четвертий", "СЗЧ", event, "у вдр з 29.07.2026", None,
             "Повернувся у в/ч А0001"],
            [5, "П1", "матрос", "П'ЯТИЙ П'ятий П'ятий", "СЗЧ", event, None, None,
             "Новенького перевели з роти в/ч А0000, відразу втік"],
        ]),
        "Алф2": (ALF2_HEADER, []),
    })

    records = ar.read_szch_to_rozp_periods(ar.load_addon_workbook(path))

    assert [(r["pib_raw"].split()[0], r["status"], r["start_date"], r["end_date"]) for r in records] == [
        ("ПЕРШИЙ", "СЗЧ", event, date(2026, 8, 9)), ("ПЕРШИЙ", "Повер", date(2026, 8, 10), None),
        ("ДРУГИЙ", "СЗЧ", event, date(2026, 7, 28)), ("ДРУГИЙ", "Повер", date(2026, 7, 29), None),
        ("ТРЕТІЙ", "СЗЧ", event, date(2026, 8, 14)), ("ТРЕТІЙ", "Повер", date(2026, 8, 15), None),
        ("ЧЕТВЕРТИЙ", "СЗЧ", event, None),
        ("П'ЯТИЙ", "СЗЧ", event, None),
    ]


def test_vp_without_a_destination_is_flagged(tmp_path):
    """Рішення користувача: "Куди вибув" порожнє чи "?" - ознака
    destination_missing (звірка з addons покаже такі дні жовтим); аркуш без
    цієї колонки - не перевіряється (жодної ознаки)."""
    header = VP_HEADER + ["Куди вибув"]
    row = lambda n, name, destination: [n, "П1", "матрос", name, "ВП", date(2026, 10, 1), date(2026, 10, 10), None,
                                        "Щорічна основна відпустка", destination]
    path = write_book61(tmp_path / "book61.xlsm", {"ВП": (header, [
        row(1, "ПЕРШИЙ Перший Перший", "м. Місто1"),
        row(2, "ДРУГИЙ Другий Другий", "?"),
        row(3, "ТРЕТІЙ Третій Третій", None),
        row(4, "ЧЕТВЕРТИЙ Четвертий Четвертий", " ?? "),
    ])})
    records = ar.read_vp_family_periods(ar.load_addon_workbook(path))
    assert [(r["pib_raw"].split()[0], r["destination_missing"]) for r in records] == [
        ("ПЕРШИЙ", False), ("ДРУГИЙ", True), ("ТРЕТІЙ", True), ("ЧЕТВЕРТИЙ", True),
    ]

    old = write_book61(tmp_path / "old.xlsm", {"ВП": (VP_HEADER, [row(1, "ПЕРШИЙ Перший Перший", None)[:-1]])})
    assert "destination_missing" not in ar.read_vp_family_periods(ar.load_addon_workbook(old))[0]


# --- рядки, які читачі пропускають ----------------------------------------------


def test_impossible_embedded_dates_are_ignored():
    assert ar._end_date_from_cell("до 31.02.2026") is None
    assert ar._order_date_from_cell("Наказ від 31.02.2026") is None


def test_alf2_readers_skip_rows_without_a_pib(tmp_path):
    path = write_book61(tmp_path / "book61.xlsm", {"Алф2": (ALF2_HEADER, [
        [1, None, "самостріл", None, None, "Виключений із списків 10.07.2026"],
    ])})
    wb = ar.load_addon_workbook(path)

    assert ar.read_alf2_order_periods(wb) == []
    assert ar.read_unmapped_alf2_people(wb) == []


def test_read_szch_to_rozp_periods_skips_rows_without_a_pib_or_an_event_date(tmp_path):
    """Розп з Алф2 - лише для тих, хто є на аркуші СЗЧ."""
    path = write_book61(tmp_path / "book61.xlsm", {
        "СЗЧ": (SZCH_HEADER, [
            [1, "Підрозділ1", "матрос", None, "СЗЧ", date(2026, 7, 1)],
            [2, "Підрозділ1", "матрос", "ПЕРШИЙ Перший Перший", "СЗЧ", None],
        ]),
        "Алф2": (ALF2_HEADER, [
            [1, None, "СЗЧ", None, None, "Виключений із списків 10.07.2026"],
            [2, "ДРУГИЙ Другий Другий", "СЗЧ", None, None, "Виключений із списків 10.07.2026"],
        ]),
    })

    assert ar.read_szch_to_rozp_periods(ar.load_addon_workbook(path)) == []


def test_read_vtraty_periods_skips_rows_without_a_pib_a_known_status_or_a_date(tmp_path):
    path = write_book61(tmp_path / "book61.xlsm", {"Втрати": (VTRATY_HEADER, [
        [1, "Підрозділ1", "матрос", None, "загибель", date(2026, 7, 1)],
        [2, "Підрозділ1", "матрос", "ПЕРШИЙ Перший Перший", "поранення", date(2026, 7, 1)],
        [3, "Підрозділ1", "матрос", "ДРУГИЙ Другий Другий", "загибель", None],
    ])})

    assert ar.read_vtraty_periods(ar.load_addon_workbook(path)) == []


def test_read_rrez_tvo_periods_treats_a_placeholder_enrollment_date_as_missing(tmp_path):
    """01.01.1990 у "Дата зарахування в списки" - заглушка book61 ("ще не
    встановлено"), як і її відсутність: РРез аж до дня перед прийомом посади.
    Рядок без ПІБ пропускається."""
    path = write_book61(tmp_path / "book61.xlsm", {"Прибулі у ВД": (RREZ_HEADER, [
        [1, "idx1", "Підрозділ1", "Посада1", "матрос", None, date(2026, 9, 22), None, date(2026, 10, 7)],
        [2, "idx2", "Підрозділ1", "Посада1", "матрос", "ПЕРШИЙ Перший Перший",
         date(2026, 9, 22), date(1990, 1, 1), date(2026, 10, 7)],
    ])})

    assert _steps(ar.read_rrez_tvo_periods(ar.load_addon_workbook(path))) == [
        ("РРез", date(2026, 9, 22), date(2026, 10, 6)),
        (ar.ANY_STATUS, date(2026, 10, 7), date(2026, 10, 7)),
    ]


def test_rozp_needs_an_order_date_on_alf2(tmp_path):
    path = write_book61(tmp_path / "book61.xlsm", {
        "СЗЧ": (SZCH_HEADER, [[1, "Підрозділ1", "матрос", "ПЕРШИЙ Перший Перший", "СЗЧ", date(2026, 7, 1)]]),
        "Алф2": (ALF2_HEADER, [[1, "ПЕРШИЙ Перший Перший", "СЗЧ", None, None, "наказ ще не підписано"]]),
    })

    records = ar.read_szch_to_rozp_periods(ar.load_addon_workbook(path))

    assert [r["status"] for r in records] == ["СЗЧ"]


_ALF1_POSITION_HEADER = ["Індексація", "П.І.Б", "Підрозділ", "Посада", "Дата наказу призначення на посаду"]


def test_people_without_a_position_from_alf1_and_alf2(tmp_path):
    """Правило "10 тис. лише на посаді" (рішення користувача 22.12.2026; реальні
    випадки - відмова фінчастини за листопад): на Алф1 "Не прийняв посаду" чи
    порожня посада - не на посаді (з наказу про нову посаду, а без нього - з
    початку); хоч один рядок з посадою - на посаді. На Алф2 "...в
    розпорядження <дата>" - з цієї дати; новий наказ про призначення на Алф1
    закінчує період напередодні. Інші накази Алф2 (виключення) - ні."""
    path = write_book61(tmp_path / "book61.xlsm", {
        "Алф1": (_ALF1_POSITION_HEADER, [
            ["x1", "ПЕРШИЙ Перший Перший", "Не прийняв посаду", None, None],
            ["x2", "ДРУГИЙ Другий Другий", "Не прийняв посаду", None, datetime(2026, 11, 27)],
            ["x3", "ТРЕТІЙ Третій Третій", "1 рота", None, None],
            ["x4", "ЧЕТВЕРТИЙ Четвертий Четвертий", "Не прийняв посаду", None, None],
            ["x5", "ЧЕТВЕРТИЙ Четвертий Четвертий", "1 рота", "Водій", None],
            ["x6", "П'ЯТИЙ П'ятий П'ятий", "1 рота", "Стрілець", datetime(2026, 12, 10)],
        ]),
        "Алф2": (ALF2_HEADER, [
            ["y1", "ШОСТИЙ Шостий Шостий", "ВП", datetime(2026, 11, 27), None, "Виведений в розпорядження 11.11.2026"],
            ["y2", "П'ЯТИЙ П'ятий П'ятий", "ШП", None, None, "Виведений в розпорядження 01.11.2026"],
            ["y3", "СЬОМИЙ Сьомий Сьомий", "звільнений", None, None, "Виключений із списків 30.12.2023"],
        ]),
    })

    periods = ar.read_no_position_periods(ar.load_addon_workbook(path))

    assert [(p["pib_raw"].split()[0], p["start_date"], p["end_date"], p["reason"], p["source_sheet"]) for p in periods] == [
        ("ПЕРШИЙ", None, None, "Не прийняв посаду", "Алф1"),
        ("ДРУГИЙ", date(2026, 11, 27), None, "Не прийняв посаду", "Алф1"),
        ("ТРЕТІЙ", None, None, "порожня посада", "Алф1"),
        ("ШОСТИЙ", date(2026, 11, 11), None, "Виведений в розпорядження 11.11.2026", "Алф2"),
        ("П'ЯТИЙ", date(2026, 11, 1), date(2026, 12, 9), "Виведений в розпорядження 01.11.2026", "Алф2"),
    ]


def test_no_position_periods_without_alf_sheets_or_columns(tmp_path):
    no_sheets = write_book61(tmp_path / "no_sheets.xlsm", {"ВЛК": (VLK_HEADER, [])})
    no_columns = write_book61(tmp_path / "no_columns.xlsm", {
        "Алф1": (["Індексація", "П.І.Б"], [["x1", "ПЕРШИЙ Перший Перший"]]),
        "Алф2": (["Індекс особи", "П.І.Б", "СТАТУС"], [["y1", "ДРУГИЙ Другий Другий", "ВП"]]),
    })

    assert ar.read_no_position_periods(ar.load_addon_workbook(no_sheets)) == []
    assert ar.read_no_position_periods(ar.load_addon_workbook(no_columns)) == []


def test_vlk_conclusions_are_the_end_dates_of_the_vlk_sheet(tmp_path):
    """Висновок ВЛК - від "Дата вибуття" до "Кінець (ВЛК)" (дата чи дата в
    тексті), рішення - у колонці результату; без кінця чи з результатом
    "Госпіталізували" (комісію не завершено) - не висновок."""
    header = VLK_HEADER + ["Діагноз при виписці, результат ВЛК"]
    path = write_book61(tmp_path / "book61.xlsm", {"ВЛК": (header, [
        [1, "1 рота", "матрос", "ПЕРШИЙ Перший Перший", "ВЛК", datetime(2026, 9, 4), datetime(2026, 9, 8),
         "Діагноз. Потребує відпустки для лікування після поранення на 30 календарних днів, "
         "Потребує тривалого лікування протягом 60 календарних днів"],
        [2, "1 рота", "матрос", "ПЕРШИЙ Перший Перший", "ВЛК", datetime(2026, 10, 18), "у ППД з 13.10.2026", None],
        [3, "1 рота", "матрос", "ДРУГИЙ Другий Другий", "ВЛК", datetime(2026, 11, 12), datetime(2026, 11, 17),
         "Госпіталізували"],
        [4, "1 рота", "матрос", "ТРЕТІЙ Третій Третій", "ВЛК", datetime(2026, 11, 12), None, None],
    ])})
    no_sheet = write_book61(tmp_path / "no_sheet.xlsm", {"ШП": (SHP_HEADER, [])})

    assert ar.read_vlk_conclusions(ar.load_addon_workbook(path)) == [
        {"pib_raw": "ПЕРШИЙ Перший Перший", "start_date": date(2026, 9, 4), "date": date(2026, 9, 8),
         "source_sheet": "ВЛК", "treatment_days": 60, "long_treatment": True, "wound": True,
         "text": "Потребує відпустки для лікування після поранення на 30 календарних днів, "
                 "Потребує тривалого лікування протягом 60 календарних днів"},
        # "Дата вибуття" пізніша за кінець (описка) - ВЛК одним днем.
        {"pib_raw": "ПЕРШИЙ Перший Перший", "start_date": date(2026, 10, 13), "date": date(2026, 10, 13),
         "source_sheet": "ВЛК", "treatment_days": None, "long_treatment": False, "wound": None, "text": ""},
    ]
    assert ar.read_vlk_conclusions(ar.load_addon_workbook(no_sheet)) == []
