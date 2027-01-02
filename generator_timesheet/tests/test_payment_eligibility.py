"""Перевірка ОБЛІК для виплат перед здачею (content/payment_eligibility.py):
10 тис. без посади, лікування понад 4 місяці без чинного строку у ВЛК і 100
тис. на ньому не через поранення. Реальні випадки - відмова фінчастини за
листопад 2026 (рішення користувача 22.12 і 25.12.2026)."""

from datetime import date, datetime

import pytest
from openpyxl import Workbook, load_workbook

from constants import STATUS_COLORS
import content.payment_eligibility as pe
from content.addon_reader import vlk_conclusion
from content.mismatch_workbook import PAYMENT_RULES_SHEET_TITLE, PAYMENT_SHEET_TITLE
from content.oblik_timesheet import Timesheet, normalize_name

_DAYS = [date(2026, 11, 30)] + [date(2026, 12, day) for day in range(1, 6)]
_HEADER = ["ПІДРОЗДІЛ", "ПОСАДА", "ЗВАННЯ", "ПІБ"] + [datetime(day.year, day.month, day.day) for day in _DAYS]


def _timesheet(tmp_path, people):
    """people: {ПІБ: [значення на кожен з _DAYS]}."""
    wb = Workbook()
    ws = wb.worksheets[0]
    ws.title = "Табель"
    ws.append(_HEADER)
    for name, values in people.items():
        ws.append(["Альфа", "Стрілець", "матрос", name, *values])
    path = tmp_path / "ОБЛІК.xlsx"
    wb.save(str(path))
    return Timesheet(str(path), "Табель")


def _period(name, status, start, end, sheet="ШП", source_file="book61"):
    return {"pib_raw": name, "status": status, "start_date": start, "end_date": end, "source_sheet": sheet,
            "source_file": source_file}


def _no_position(name, start, end=None, reason="Не прийняв посаду", sheet="Алф1"):
    return {"pib_raw": name, "start_date": start, "end_date": end, "reason": reason, "source_sheet": sheet,
            "source_file": "book61"}


def _vlk(name, day, decision="Обмежено придатний", started=None, note=None, source_file="ЦВС"):
    """Висновок ВЛК від day; started - початок самої ВЛК, note - колонка
    "Травма ..." ЦВС."""
    return {**vlk_conclusion(name, started, day, "ВЛК", decision, note), "source_file": source_file}


_LONG_TREATMENT = "Потребує тривалого лікування протягом {} календарних днів"


def _flagged(violations, rule):
    return {violation["roster_pib_raw"].split()[0]: [day for day, _value in violation["days"]]
            for violation in violations if violation["rule"] == rule}


def test_ten_thousand_only_for_people_on_a_position(tmp_path):
    """Реальні випадки: "Не прийняв посаду" на Алф1 без наказу - увесь місяць
    (фінчастина: "не займає жодної посади"), з наказом про нову посаду - з
    нього (перештат під час відрядження), виведений у розпорядження на Алф2 -
    з дати наказу до нового призначення. Лише 10 і 10_МЕД: 30/100 і статуси
    правило не чіпає."""
    timesheet = _timesheet(tmp_path, {
        "ПЕРШИЙ Перший Перший": [10, "10_МЕД", 30, 100, "ВП", 10],
        "ДРУГИЙ Другий Другий": [10, 10, 10, 10, 10, 10],
        "ТРЕТІЙ Третій Третій": [10, 10, 10, 10, 10, 10],
        "ЧЕТВЕРТИЙ Четвертий Четвертий": [10, 10, 10, 10, 10, 10],
    })
    no_position = [
        _no_position("ПЕРШИЙ Перший Перший", None),
        _no_position("ДРУГИЙ Другий Другий", date(2026, 12, 3)),
        _no_position("ТРЕТІЙ Третій Третій", date(2026, 12, 1), date(2026, 12, 2),
                     reason="Виведений в розпорядження 01.12.2026", sheet="Алф2"),
    ]

    violations = pe.find_payment_rule_violations(timesheet, no_position=no_position)

    assert _flagged(violations, pe.POSITION_RULE) == {
        "ПЕРШИЙ": [date(2026, 11, 30), date(2026, 12, 1), date(2026, 12, 5)],
        "ДРУГИЙ": [date(2026, 12, 3), date(2026, 12, 4), date(2026, 12, 5)],
        "ТРЕТІЙ": [date(2026, 12, 1), date(2026, 12, 2)],
    }
    texts = {violation["roster_pib_raw"].split()[0]: pe.position_texts(violation) for violation in violations}
    assert texts == {
        "ПЕРШИЙ": {"why": "Не прийняв посаду", "source": "book61, аркуш «Алф1»"},
        "ДРУГИЙ": {"why": "Не прийняв посаду; наказ про призначення на посаду від 03.12.2026",
                   "source": "book61, аркуш «Алф1»"},
        "ТРЕТІЙ": {"why": "Виведений в розпорядження 01.12.2026", "source": "book61, аркуш «Алф2»"},
    }


def test_new_arrival_without_a_position_gets_own_section(tmp_path):
    """Рішення користувача 22.12.2026: новоприбулому (НОВ, Адап, БЗВП - статус
    за 10) 10 тис. платять, лише коли він уже на посаді й проходить підготовку
    в нашій частині; інакше - РРез чи Навч. Такі дні - окремим правилом зі
    своєю порадою, решта (ППД за 10) - як і раніше."""
    timesheet = _timesheet(tmp_path, {"ПЕРШИЙ Перший Перший": [10] * 6, "ДРУГИЙ Другий Другий": [10] * 6})
    rows = timesheet.person_rows()
    first, second = (rows[pe.normalize_name(name)] for name in ("ПЕРШИЙ Перший Перший", "ДРУГИЙ Другий Другий"))
    for day in _DAYS:
        timesheet.statuses_behind_numbers[(first, day)] = "НОВ" if day < date(2026, 12, 3) else "ППД"
        timesheet.statuses_behind_numbers[(second, day)] = "ППД"
    no_position = [_no_position("ПЕРШИЙ Перший Перший", None), _no_position("ДРУГИЙ Другий Другий", None)]

    violations = pe.find_payment_rule_violations(timesheet, no_position=no_position)

    assert _flagged(violations, pe.NEW_ARRIVAL_RULE) == {"ПЕРШИЙ": _DAYS[:3]}
    assert _flagged(violations, pe.POSITION_RULE) == {"ПЕРШИЙ": _DAYS[3:], "ДРУГИЙ": _DAYS}


def test_until_limits_the_checked_days(tmp_path):
    timesheet = _timesheet(tmp_path, {"ПЕРШИЙ Перший Перший": [10] * 6})

    violations = pe.find_payment_rule_violations(timesheet, no_position=[_no_position("ПЕРШИЙ Перший Перший", None)],
                                                 until=date(2026, 12, 1))

    assert _flagged(violations, pe.POSITION_RULE) == {"ПЕРШИЙ": [date(2026, 11, 30), date(2026, 12, 1)]}


_ON_TREATMENT = ["10_МЕД"] * 6


def test_treatment_of_less_than_four_months_needs_no_vlk(tmp_path):
    timesheet = _timesheet(tmp_path, {"ПЕРШИЙ Перший Перший": _ON_TREATMENT})
    records = [_period("ПЕРШИЙ Перший Перший", "ШП", date(2026, 9, 1), None)]

    assert pe.find_payment_rule_violations(timesheet, period_records=records) == []


def test_treatment_of_more_than_four_months_without_vlk_is_flagged(tmp_path):
    """Лікування з 01.07 (book61 до 29.11, далі - Табель): 4 місяці - 01.11, і
    всі дні з виплатою позначено; текстовий статус (ВПСЗ - не виплата) - ні,
    але лікування не перериває."""
    timesheet = _timesheet(tmp_path, {"ПЕРШИЙ Перший Перший": ["10_МЕД", "ВПСЗ", "10_МЕД", "100_ВПБП", 30, "10_МЕД"]})
    records = [_period("ПЕРШИЙ Перший Перший", "ШП", date(2026, 7, 1), date(2026, 11, 29))]

    violations = pe.find_payment_rule_violations(timesheet, period_records=records)

    assert [(violation["rule"], violation["days"]) for violation in violations] == [
        (pe.VLK_RULE, [(date(2026, 11, 30), "10_МЕД"), (date(2026, 12, 2), "10_МЕД"), (date(2026, 12, 3), "100_ВПБП")]),
    ]
    assert pe.vlk_texts(violations[0]) == {
        "start": "01.07.2026", "mark": "01.11.2026", "last": "немає", "written": "-", "why": "ВЛК у книгах немає",
        "source": "Лікування: book61 (ШП), ОБЛІК",
    }


def _treated(tmp_path, conclusions, records=(), start=date(2026, 7, 1), values=_ON_TREATMENT, status="БПШП"):
    """Порушення людини, що лікується з start (запис status у book61)."""
    timesheet = _timesheet(tmp_path, {"ПЕРШИЙ Перший Перший": values})
    return pe.find_payment_rule_violations(
        timesheet, period_records=[_period("ПЕРШИЙ Перший Перший", status, start, None), *records],
        vlk_conclusions=conclusions)


def test_treatment_is_paid_while_the_vlk_term_lasts(tmp_path):
    """Реальний випадок (рішення користувача 25.12.2026): лікування з 10.07,
    ВЛК 28.11-16.12 - "потребує тривалого лікування протягом 60 календарних
    днів", тож виплата правильна - і за 30.11, день самої ВЛК. ЦВС ту саму ВЛК
    записала без цього строку, лише з відпусткою, - вистачає book61."""
    name = "ПЕРШИЙ Перший Перший"
    leave = "Потребує відпустки для лікування після поранення на 30 календарних днів"

    violations = _treated(tmp_path, [
        _vlk(name, date(2026, 10, 30), "вп за станом здоров`я на 30 діб"),
        _vlk(name, date(2026, 12, 16), leave, started=date(2026, 11, 28)),
        _vlk(name, date(2026, 12, 16), f"{leave}, {_LONG_TREATMENT.format(60)}", started=date(2026, 12, 1),
             source_file="book61"),
    ], start=date(2026, 7, 10))

    assert violations == []


def test_last_paid_day_is_the_conclusion_day_plus_the_term(tmp_path):
    """ВЛК 05.08 на 120 днів - по 03.12 включно; далі не оплачується."""
    violations = _treated(tmp_path, [_vlk("ПЕРШИЙ Перший Перший", date(2026, 8, 5), _LONG_TREATMENT.format(120))])

    assert _flagged(violations, pe.VLK_RULE) == {"ПЕРШИЙ": [date(2026, 12, 4), date(2026, 12, 5)]}
    assert pe.vlk_texts(violations[0]) == {
        "start": "01.07.2026", "mark": "01.11.2026", "last": "05.08.2026",
        "written": "Потребує тривалого лікування протягом 120 календарних днів",
        "why": "Строк за ВЛК закінчився 03.12.2026 (120 днів від 05.08.2026)",
        "source": "Лікування: book61 (ШП), ОБЛІК\nВЛК: ЦВС (ВЛК)",
    }


@pytest.mark.parametrize("decision, why", [
    ("Обмежено придатний", "У ВЛК не написано «потребує тривалого лікування»"),
    ("Потребує відпустки для лікування на 30 діб", "У ВЛК не написано «потребує тривалого лікування»"),
    ("Потребує тривалого лікування", "У ВЛК не вказано, скільки днів триватиме лікування"),
])
def test_recent_vlk_without_a_term_is_not_enough(tmp_path, decision, why):
    """Рішення користувача 25.12.2026: самої свіжої ВЛК (цього чи минулого
    місяця) вже не вистачає - має бути строк тривалого лікування."""
    violations = _treated(tmp_path, [_vlk("ПЕРШИЙ Перший Перший", date(2026, 11, 20), decision)])

    assert _flagged(violations, pe.VLK_RULE) == {"ПЕРШИЙ": _DAYS}
    texts = pe.vlk_texts(violations[0])
    assert (texts["last"], texts["written"], texts["why"]) == ("20.11.2026", decision, why)


def test_each_reason_gets_its_own_row(tmp_path):
    """Строк ВЛК 29.07 закінчився 26.11, а ВЛК 02.12 нового не дала: до 02.12 і
    після - різні пояснення, тож два рядки."""
    name = "ПЕРШИЙ Перший Перший"

    violations = _treated(tmp_path, [_vlk(name, date(2026, 7, 29), _LONG_TREATMENT.format(120)),
                                     _vlk(name, date(2026, 12, 2), "Обмежено придатний")])

    assert [[day for day, _value in violation["days"]] for violation in violations] == [_DAYS[:2], _DAYS[2:]]
    ended = "Строк за ВЛК закінчився 26.11.2026 (120 днів від 29.07.2026)"
    first, second = map(pe.vlk_texts, violations)
    assert (first["last"], first["why"]) == ("29.07.2026", ended)
    assert (second["last"], second["why"]) == ("02.12.2026", f"{ended}, а ВЛК 02.12.2026 нового строку не дала")
    assert second["written"] == ("29.07.2026: Потребує тривалого лікування протягом 120 календарних днів\n"
                                 "02.12.2026: Обмежено придатний")


def test_days_before_the_next_vlk_name_it(tmp_path):
    """ВЛК 02.12-04.12 дала строк: з 02.12 оплачується, а до неї - ні, і звіт
    каже, з якого дня вона діє."""
    violations = _treated(tmp_path, [_vlk("ПЕРШИЙ Перший Перший", date(2026, 12, 4), _LONG_TREATMENT.format(60),
                                          started=date(2026, 12, 2))])

    assert _flagged(violations, pe.VLK_RULE) == {"ПЕРШИЙ": _DAYS[:2]}
    assert pe.vlk_texts(violations[0])["why"] == "ВЛК у книгах немає\nНаступна ВЛК діє з 02.12.2026"


def test_unfinished_vlk_is_named(tmp_path):
    """ВЛК ще триває (запис без кінця) - висновку немає, але звіт про неї каже:
    інакше "ВЛК у книгах немає" суперечить книзі."""
    open_vlk = _period("ПЕРШИЙ Перший Перший", "ВЛК", date(2026, 11, 20), None, sheet="ВЛК", source_file="ЦВС")

    violations = _treated(tmp_path, [], records=[open_vlk])

    assert _flagged(violations, pe.VLK_RULE) == {"ПЕРШИЙ": _DAYS}
    assert pe.vlk_texts(violations[0])["why"] == (
        "ВЛК у книгах немає\nНова ВЛК триває з 20.11.2026, висновку ще немає")


@pytest.mark.parametrize("name_in_book", ["ПЕРШИЙ Перший Першийоаич", "ПЕРШИЙ ПершийПершийович"])
def test_vlk_with_a_typo_in_the_name_is_found(tmp_path, name_in_book):
    """Реальні випадки: у ЦВС ВЛК на 120 днів записано з опискою в по батькові,
    а в інших рядках ПІБ - без пробілу: виплату зупинило б, хоч ВЛК є."""
    timesheet = _timesheet(tmp_path, {"ПЕРШИЙ Перший Першийович": _ON_TREATMENT})

    violations = pe.find_payment_rule_violations(
        timesheet, period_records=[_period(name_in_book, "БПШП", date(2026, 7, 1), None)],
        vlk_conclusions=[_vlk(name_in_book, date(2026, 8, 3), _LONG_TREATMENT.format(120))])

    # Лікування теж видно лише з рядка з опискою: строк по 01.12, далі - порушення.
    assert _flagged(violations, pe.VLK_RULE) == {"ПЕРШИЙ": _DAYS[2:]}


_HUNDRED = ["100_ВПБП", "100_БПШП", "10_МЕД", "100_ВПБП", "ВПСЗ", "100_ВПБП"]
_LONG_LEAVE = _vlk("ПЕРШИЙ Перший Перший", date(2026, 10, 1), _LONG_TREATMENT.format(120))


@pytest.mark.parametrize("status, conclusions, records, is_somatic", [
    ("ШП", (), (), True),
    ("ШП/ЛМР/ВПСЗ", (), (), True),
    ("БПШП", (), (), False),
    # Хоч один запис цього лікування - після поранення.
    ("ШП", (), (_period("ПЕРШИЙ Перший Перший", "БПШП", date(2026, 9, 1), date(2026, 9, 9)),), False),
    # Поранення давнього, іншого лікування не рахується.
    ("ШП", (), (_period("ПЕРШИЙ Перший Перший", "БПШП", date(2026, 1, 1), date(2026, 1, 9)),
                _period("ПЕРШИЙ Перший Перший", "ППД", date(2026, 1, 10), date(2026, 6, 20), sheet="ППД")), True),
    # Відпустка за станом здоров'я сама про причину не каже, а після полону - ШП чи БПШП.
    ("ВПСЗ", (), (), False),
    ("ШП/БПШП/ДТЛ", (), (), False),
    ("ВПСЗ", (_vlk("ПЕРШИЙ Перший Перший", date(2026, 9, 3), note="тяжке не по пораненню"),), (), True),
    ("ШП", (_vlk("ПЕРШИЙ Перший Перший", date(2026, 9, 3), note="тяжке по пораненню"),), (), False),
    ("ШП", (_vlk("ПЕРШИЙ Перший Перший", date(2026, 9, 3), "вп після поранення на 30 діб"),), (), False),
])
def test_hundred_thousand_for_long_treatment_only_after_a_wound(tmp_path, status, conclusions, records, is_somatic):
    """Рішення користувача 25.12.2026: понад 4 місяці лікування 100 тис. (БПШП,
    ВПБП) - лише після поранення, а соматика - 10_МЕД. Реальний випадок:
    підрозділ подає ВПБП, а в книгах - ШП і ВЛК "у зв'язку з хворобою"."""
    violations = _treated(tmp_path, [_LONG_LEAVE, *conclusions], records=records, values=_HUNDRED, status=status)

    days = [_DAYS[index] for index in (0, 1, 3, 5)]
    assert _flagged(violations, pe.SOMATIC_RULE) == ({"ПЕРШИЙ": days} if is_somatic else {})
    assert len(violations) == is_somatic


def test_earlier_combat_wound_keeps_the_hundred_thousand(tmp_path):
    """Реальний випадок: бойова травма в січні, а лікування її наслідків з
    перервами книги далі пишуть як соматику й "у зв'язку з хворобою". ОБЛІК
    каже ВПБП - 100 тис. лишаються, і рядка про посаду (10 тис.) теж немає.
    Перерва в лікуванні понад 30 днів - це вже інше лікування."""
    name = "ПЕРШИЙ Перший Перший"
    timesheet = _timesheet(tmp_path, {name: ["100_ВПБП"] * len(_DAYS)})
    illness = [_period(name, "ШП", date(2026, 4, 18), None),
               _period(name, "ШП/ЛМР/ВПСЗ", date(2026, 4, 18), None, "СОМАТИКА-ПОРАНЕНІ", "ЦВС")]
    vlks = [_vlk(name, date(2026, 11, 26), "у зв'язку з хворобою на 30 діб та " + _LONG_TREATMENT.format(45),
                 note="не поранення")]
    no_position = [_no_position(name, date(2026, 11, 11), reason="Виведений в розпорядження 11.11.2026", sheet="Алф2")]

    def rules(*records, conclusions=()):
        return {violation["rule"] for violation in pe.find_payment_rule_violations(
            timesheet, illness + list(records), no_position, vlks + list(conclusions))}

    assert rules() == {pe.SOMATIC_RULE, pe.POSITION_RULE}
    wound = _period(name, "БПШП", date(2026, 1, 25), date(2026, 1, 27), "СОМАТИКА-ПОРАНЕНІ", "ЦВС")
    assert rules(wound) == {pe.SOMATIC_RULE, pe.POSITION_RULE}
    leave = _period(name, "ВПСЗ", date(2026, 2, 8), date(2026, 3, 19), "ВП")  # до 18.04 - рівно 30 днів
    assert rules(wound, leave) == set()
    assert rules(leave, conclusions=[_vlk(name, date(2026, 2, 9), note="тяжке по пораненню")]) == set()
    shorter = _period(name, "ВПСЗ", date(2026, 2, 8), date(2026, 3, 18), "ВП")
    assert rules(wound, shorter) == {pe.SOMATIC_RULE, pe.POSITION_RULE}


def test_somatic_treatment_of_less_than_four_months_is_left_alone(tmp_path):
    assert _treated(tmp_path, [], start=date(2026, 9, 1), values=_HUNDRED, status="ШП") == []


def test_somatic_texts_say_what_the_books_say(tmp_path):
    name = "ПЕРШИЙ Перший Перший"
    illness = "Потребує відпустки для лікування у зв`язку з хворобою на 30 діб та потребує лікування на 90 діб"

    violations = _treated(tmp_path, [
        _vlk(name, date(2026, 9, 3), "Обмежено придатний", note="не по пораненню (соматичний)"),
        _vlk(name, date(2026, 10, 20), illness),
    ], records=[_period(name, "ШП/ЛМР/ВПСЗ", date(2026, 8, 1), None, sheet="СОМАТИКА-ПОРАНЕНІ", source_file="ЦВС")],
        values=_HUNDRED, status="ШП")

    assert pe.somatic_texts(violations[0]) == {
        "start": "01.07.2026",
        "why": f"У книгах лікування записано як ШП, ШП/ЛМР/ВПСЗ, а не після поранення\nВЛК 20.10.2026: «{illness}»",
        "source": "book61 (ШП), ЦВС (СОМАТИКА-ПОРАНЕНІ, ВЛК)",
    }
    noted = _treated(tmp_path, [_LONG_LEAVE, _vlk(name, date(2026, 9, 3), note="не по пораненню (соматичний)")],
                     values=_HUNDRED, status="ВПСЗ")
    assert pe.somatic_texts(noted[0])["why"] == "ВЛК 03.09.2026: не по пораненню"


def test_position_is_checked_for_the_corrected_value(tmp_path):
    """100_ВПБП посади не потребує, а 10_МЕД, яким її замінено, - так."""
    timesheet = _timesheet(tmp_path, {"ПЕРШИЙ Перший Перший": ["100_ВПБП"] * 6})
    violations = pe.find_payment_rule_violations(
        timesheet, period_records=[_period("ПЕРШИЙ Перший Перший", "ШП", date(2026, 7, 1), None)],
        no_position=[_no_position("ПЕРШИЙ Перший Перший", date(2026, 12, 4), sheet="Алф2")],
        vlk_conclusions=[_LONG_LEAVE])

    assert _flagged(violations, pe.SOMATIC_RULE) == {"ПЕРШИЙ": _DAYS}
    assert [violation["days"] for violation in violations if violation["rule"] == pe.POSITION_RULE] == [
        [(date(2026, 12, 4), "10_МЕД"), (date(2026, 12, 5), "10_МЕД")]]


def test_old_open_treatment_record_ends_at_the_next_event(tmp_path):
    """Давній рядок без дати виписки (2025) закінчується перед наступною
    подією людини - інакше лікування тяглося б роками. Тут нове лікування з
    25.11 - менше 4 місяців."""
    timesheet = _timesheet(tmp_path, {"ПЕРШИЙ Перший Перший": _ON_TREATMENT})
    records = [
        _period("ПЕРШИЙ Перший Перший", "ШП/ЛМР/ВПСЗ", date(2025, 1, 1), None, sheet="СОМАТИКА-ПОРАНЕНІ"),
        _period("ПЕРШИЙ Перший Перший", "ППД", date(2025, 2, 1), date(2026, 11, 10), sheet="ППД"),
        _period("ПЕРШИЙ Перший Перший", "ШП", date(2026, 11, 25), None),
    ]

    assert pe.find_payment_rule_violations(timesheet, period_records=records) == []


def test_exemption_from_physical_load_is_not_treatment(tmp_path):
    """ЗВФН (звільнений від фізичних навантажень) - людина служить: його
    записи лікування не продовжують."""
    timesheet = _timesheet(tmp_path, {"ПЕРШИЙ Перший Перший": _ON_TREATMENT})
    records = [_period("ПЕРШИЙ Перший Перший", "ЗВФН", date(2026, 1, 1), date(2026, 11, 29),
                       sheet="Звільнення від фіз навантажень", source_file="ЦВС")]

    assert pe.find_payment_rule_violations(timesheet, period_records=records) == []


def test_status_behind_the_value_decides_whether_it_is_treatment(tmp_path):
    """10 за ВД (statuses_behind_numbers) - не лікування, хоч у книзі давнє
    лікування; 100_БПШП за БПШП (statuses_behind_categories) - лікування."""
    timesheet = _timesheet(tmp_path, {
        "ПЕРШИЙ Перший Перший": [10] * 6,
        "ДРУГИЙ Другий Другий": ["100_БПШП"] * 6,
    })
    first_row, second_row = timesheet.person_rows().values()
    for day in _DAYS:
        timesheet.statuses_behind_numbers[(first_row, day)] = "ВД"
        timesheet.statuses_behind_categories[(second_row, day)] = "БПШП"
    records = [_period(name, "ШП", date(2026, 6, 1), date(2026, 11, 29))
               for name in ("ПЕРШИЙ Перший Перший", "ДРУГИЙ Другий Другий")]

    violations = pe.find_payment_rule_violations(timesheet, period_records=records)

    assert _flagged(violations, pe.VLK_RULE) == {"ДРУГИЙ": _DAYS}


def test_treatment_that_starts_within_the_month_is_not_traced_back(tmp_path):
    """Лікування в Табелі почалося після РВЗ (100) - це новий епізод, давнє
    лікування з книги до нього не приєднується."""
    timesheet = _timesheet(tmp_path, {"ПЕРШИЙ Перший Перший": [100, "10_МЕД", "10_МЕД", "10_МЕД", "10_МЕД", "10_МЕД"]})
    records = [_period("ПЕРШИЙ Перший Перший", "ШП", date(2026, 5, 1), date(2026, 11, 29))]

    assert pe.find_payment_rule_violations(timesheet, period_records=records) == []


def test_long_treatment_payments_are_corrected(tmp_path):
    """Рішення користувача 23.12 і 25.12.2026: дні лікування понад 4 місяці без
    чинного строку у ВЛК ОБЛІК для виплат пише НеВип (не виплачувати) замість
    виплати, а 100 тис. не через поранення - 10_МЕД; 10 тис. без посади
    лишаються лише попередженням - там людина вирішує, що поставити."""
    timesheet = _timesheet(tmp_path, {
        "ПЕРШИЙ Перший Перший": ["10_МЕД", "ВПСЗ", "10_МЕД", "100_ВПБП", 30, "10_МЕД"],
        "ДРУГИЙ Другий Другий": [10] * 6,
        "ТРЕТІЙ Третій Третій": ["100_ВПБП"] * 6,
    })
    violations = pe.find_payment_rule_violations(
        timesheet, period_records=[_period("ПЕРШИЙ Перший Перший", "ШП", date(2026, 7, 1), date(2026, 11, 29)),
                                   _period("ТРЕТІЙ Третій Третій", "ШП", date(2026, 7, 1), None)],
        no_position=[_no_position("ДРУГИЙ Другий Другий", date(2026, 11, 1))],
        vlk_conclusions=[_vlk("ТРЕТІЙ Третій Третій", date(2026, 11, 1), _LONG_TREATMENT.format(32))],
    )

    assert pe.correct_payments(timesheet, violations) == {pe.VLK_RULE: 2, pe.SOMATIC_RULE: 1}

    rows = timesheet.person_rows()
    def cells(name):
        return [timesheet.ws.cell(row=rows[normalize_name(name)], column=col)
                for col, _day in pe.checked_date_columns(timesheet)]
    assert [cell.value for cell in cells("ПЕРШИЙ Перший Перший")] == ["НеВип", "ВПСЗ", "НеВип", "НеВип", 30, "10_МЕД"]
    # Строк за ВЛК - по 03.12 включно.
    third = cells("ТРЕТІЙ Третій Третій")
    assert [cell.value for cell in third] == ["10_МЕД"] * 4 + ["НеВип"] * 2
    assert [third[index].fill.fgColor.rgb for index in (0, 5)] == [STATUS_COLORS["10_МЕД"], STATUS_COLORS["НеВип"]]
    assert [cell.value for cell in cells("ДРУГИЙ Другий Другий")] == [10] * 6


def test_ignored_days_are_dropped():
    violations = [
        {"roster_pidrozdil": "Альфа", "roster_pib_raw": "ПЕРШИЙ  Перший Перший", "rule": pe.POSITION_RULE,
         "details": {}, "days": [(date(2026, 12, 1), 10), (date(2026, 12, 2), 10)]},
        {"roster_pidrozdil": "Альфа", "roster_pib_raw": "ДРУГИЙ Другий Другий", "rule": pe.POSITION_RULE,
         "details": {}, "days": [(date(2026, 12, 1), 10)]},
    ]
    ignore = [("перший перший перший", date(2026, 12, 2), date(2026, 12, 2)),
              ("ДРУГИЙ Другий Другий", date(2026, 11, 1), date(2026, 12, 31))]

    assert pe.drop_ignored(violations, ignore) == [{**violations[0], "days": [(date(2026, 12, 1), 10)]}]


def test_day_ranges():
    assert pe.day_ranges([date(2026, 12, 2), date(2026, 11, 30), date(2026, 12, 1), date(2026, 12, 5)]) == \
        "30.11-02.12, 05.12"


@pytest.mark.parametrize("count, expected", [
    (1, "1 день"), (2, "2 дні"), (11, "11 днів"), (13, "13 днів"), (21, "21 день"), (44, "44 дні"), (60, "60 днів"),
    (112, "112 днів"), (120, "120 днів"),
])
def test_days_text(count, expected):
    assert pe._days_text(count) == expected


def _report_violations():
    vlk = {"roster_pidrozdil": "Альфа", "roster_pib_raw": "ПЕРШИЙ Перший Перший", "rule": pe.VLK_RULE,
           "details": {"start": date(2026, 7, 1), "mark": date(2026, 11, 1), "chain": [], "last_vlk": None,
                       "ended_vlk": None, "later_vlk": None, "open_vlk": None},
           "days": [(date(2026, 12, 1), "10_МЕД"), (date(2026, 12, 2), "100_БПШП")]}
    position = {"roster_pidrozdil": "Браво", "roster_pib_raw": "ДРУГИЙ Другий Другий", "rule": pe.POSITION_RULE,
                "details": {"reason": "Не прийняв посаду", "order_date": None, "source_file": "book61",
                            "source_sheet": "Алф1"},
                "days": [(date(2026, 12, 1), 10)]}
    somatic = {"roster_pidrozdil": "Чарлі", "roster_pib_raw": "ТРЕТІЙ Третій Третій", "rule": pe.SOMATIC_RULE,
               "details": {"start": date(2026, 6, 1), "mark": date(2026, 10, 1), "chain": [],
                           "evidence": [_period("ТРЕТІЙ Третій Третій", "ШП", date(2026, 6, 1), None)]},
               "days": [(date(2026, 12, 3), "100_ВПБП")]}
    return [vlk, position, somatic]


def test_report_sheet_gives_new_arrivals_own_advice(tmp_path):
    """Новоприбулим - своя порада (РРез чи Навч), без варіанта "ТВО"."""
    path = tmp_path / "mis_match.xlsx"
    new_arrival = {**_report_violations()[1], "rule": pe.NEW_ARRIVAL_RULE}

    pe.write_payment_rules_report([new_arrival], str(path))

    values = [row[0] for row in load_workbook(str(path))[PAYMENT_RULES_SHEET_TITLE].iter_rows(values_only=True)]
    assert values[1] == "ОБЛІК для виплат · 1 людина: новоприбулі без посади - 1 людина"
    assert "1. Новоприбулий не на посаді - 10 тис. не платимо (1 людина)" in values
    hint = str(values[values.index("1. Новоприбулий не на посаді - 10 тис. не платимо (1 людина)") + 1])
    assert "РРез" in hint and "Навч" in hint and "ТВО)" in hint and "Ігнорування" not in hint


def test_report_sheet_is_written_and_removed_without_touching_other_sheets(tmp_path):
    """Прохання користувача 22.12.2026 ("Підстава" одним рядком - не
    зрозуміти): розділ на кожне правило з поясненням, дати - окремими
    колонками, а якою має бути ВЛК - окремо."""
    path = tmp_path / "mis_match.xlsx"
    wb = Workbook()
    wb.worksheets[0].title = PAYMENT_SHEET_TITLE
    wb.save(str(path))

    assert pe.write_payment_rules_report(_report_violations(), str(path)) == str(path)
    book = load_workbook(str(path))
    assert book.sheetnames == [PAYMENT_SHEET_TITLE, PAYMENT_RULES_SHEET_TITLE]
    values = [list(row) for row in book[PAYMENT_RULES_SHEET_TITLE].iter_rows(values_only=True)]
    assert values[0][0] == "Виплати, які фінчастина не прийме"
    assert values[1][0] == ("ОБЛІК для виплат · 3 людини: без посади - 1 людина, без чинного строку у ВЛК - 1 людина, "
                            "100 тис. не через поранення - 1 людина")
    sections = [row[0] for row in values if str(row[0]).startswith(("1. ", "2. ", "3. "))]
    assert sections == ["1. Не на посаді - 10 тис. не платимо (1 людина)",
                        "2. Лікування понад 4 місяці без чинного строку у ВЛК - не платимо (1 людина)",
                        "3. Лікування понад 4 місяці не через поранення - 10_МЕД, а не 100 тис. (1 людина)"]
    # Далі 13 колонок - лише приховані дані списків "Ігнорувати".
    rows = {row[2]: [value for value in row[:13] if value is not None] for row in values if row[0] == 1}
    assert rows["ДРУГИЙ Другий Другий"] == [1, "Браво", "ДРУГИЙ Другий Другий", "01.12", 1, "10", "Не прийняв посаду",
                                            "book61, аркуш «Алф1»"]
    assert rows["ПЕРШИЙ Перший Перший"] == [1, "Альфа", "ПЕРШИЙ Перший Перший", "01.12-02.12", 2,
                                            "10_МЕД, 100_БПШП →\nНеВип",
                                            "01.07.2026", "01.11.2026", "немає", "-", "ВЛК у книгах немає",
                                            "Лікування: ОБЛІК"]
    assert rows["ТРЕТІЙ Третій Третій"] == [1, "Чарлі", "ТРЕТІЙ Третій Третій", "03.12", 1, "100_ВПБП →\n10_МЕД",
                                            "01.06.2026", "У книгах лікування записано як ШП, а не після поранення",
                                            "book61 (ШП)"]
    # Фільтр на аркуш - один: на шапці першого розділу, з одним його записом.
    top = next(number for number, row in enumerate(values, start=1) if row[0] == sections[0]) + 2
    sheet = book[PAYMENT_RULES_SHEET_TITLE]
    assert sheet.cell(row=top, column=3).value == "ПІБ"
    assert sheet.auto_filter.ref.startswith(f"A{top}:") and sheet.auto_filter.ref.endswith(str(top + 1))
    assert sheet.sheet_properties.tabColor is None  # окремий колір - лише у звірок підрозділів

    assert pe.write_payment_rules_report([], str(path)) is None
    assert load_workbook(str(path)).sheetnames == [PAYMENT_SHEET_TITLE]
