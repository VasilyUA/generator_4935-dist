"""ТВО в таблиці "Хто ознайомлюється" книги налаштувань (content/officials.py):
рядок з "ТВО" = Так діє, коли штатного немає, він за ОБЛІК.xlsx не в РВЗ чи
сам ТВО вищої посади; "ТВО" = Ні - рядок вимкнено; на посаді нікого -
заступника немає в шапці, завданнях і аркуші доведення; ЗКБ - ТВО КБ без заміни
на своїй посаді виконує обов'язки обох. Імена вигадані."""
from datetime import date, datetime

import pytest

import constants
from content.br_helpers import find_higher_commander
from content.entry_exit import initials
from content.money_report_helpers import get_tvo_commander_periods
from content.officials import (
    BEGINNING, FOREVER, Officials, is_vacant_title, officials_in_use, staffed, tvo_rows,
)
from formatting.acquaintance_sheet import acquaintance_people, missing_recipients
from utils.validation import validate_battalion_commander_exists

KB = "Командир батальйону"
NSH = "Начальник штабу-заступник командира батальйону"
PRESENT = ("100", "70", "170", "30", "РВЗ")
DAYS = [datetime(2026, 12, day) for day in range(1, 6)]


def _person(short, pib, tvo=None, rank="майор", position=""):
    return {"short": short, "position": position or f"Посада {short}", "rank": rank, "pib": pib, "tvo": tvo}


def _oblik(pib, values, position="Стрілець"):
    return {"ПОСАДА": position, "ЗВАННЯ": "майор", "ПІБ": pib, **dict(zip(DAYS, values))}


STAFF = _person("ЗКБзО", "ПЕРШИЙ Перший Першович")
ACTING = _person("ЗКБзО", "ДРУГИЙ Другий Другович", tvo=True, rank="капітан")


def _officials(people, rows, titles=()):
    return Officials(people, rows, DAYS, PRESENT, titles)


@pytest.mark.parametrize("day, expected", [
    (DAYS[0], "ПЕРШИЙ Перший Першович"),  # 100 - у РВЗ
    (DAYS[1], "ДРУГИЙ Другий Другович"),  # ВП - замість нього ТВО
    (DAYS[2], "ДРУГИЙ Другий Другович"),  # шпиталь
    (DAYS[3], "ДРУГИЙ Другий Другович"),  # 10 - ППД, не РВЗ
    (DAYS[4], "ПЕРШИЙ Перший Першович"),  # порожня клітинка - на посаді
])
def test_acting_replaces_staff_when_staff_is_not_in_rvz(day, expected):
    officials = _officials([STAFF, ACTING], [_oblik("ПЕРШИЙ Перший Першович", [100, "ВП", "ШП", 10, None])])

    assert [person["pib"] for person in officials.on("зкбзо", day)] == [expected]


def test_empty_cell_read_by_pandas_as_nan_means_staff_is_on_position():
    officials = _officials([STAFF, ACTING], [_oblik("ПЕРШИЙ Перший Першович", [float("nan"), 100.0, "ВП", 100, 100])])

    assert officials.on("ЗКБзО", DAYS[0]) == [STAFF]
    assert officials.on("ЗКБзО", DAYS[1]) == [STAFF]
    empty_month = [_oblik("ПЕРШИЙ Перший Першович", [float("nan")] * 5)]
    assert _officials([STAFF], empty_month).vacancies(DAYS) == []


def test_switched_off_acting_is_kept_but_ignored():
    switched_off = dict(ACTING, tvo=False)
    officials = _officials([STAFF, switched_off], [_oblik("ПЕРШИЙ Перший Першович", ["ВП"] * 5)])

    assert officials.on("ЗКБзО", DAYS[0]) == []  # штатний у відпустці, а ТВО вимкнено - нікого
    assert _officials([STAFF, switched_off], [_oblik("ПЕРШИЙ Перший Першович", [100] * 5)]).on("ЗКБзО", DAYS[0]) == [STAFF]
    assert missing_recipients(["ЗКБзО"], [switched_off]) == ["ЗКБзО"]


def test_position_without_staff_is_held_by_acting_every_day():
    acting = _person("1 рмп", "ТРЕТІЙ Третій Третьович", tvo=True, position="ТВО командира 1 рмп")

    assert _officials([acting], []).on("1 рмп", DAYS[0]) == [acting]
    assert Officials([acting]).on("1 рмп") == [acting]  # і без ОБЛІК.xlsx


def test_staff_missing_from_oblik_is_not_on_position():
    officials = _officials([STAFF, ACTING], [_oblik("ІНШИЙ Інший Іншович", [100] * 5)])

    assert officials.on("ЗКБзО", DAYS[0]) == [ACTING]  # ТВО, якого теж немає в ОБЛІК, - на місці
    assert officials.missing_in_oblik() == [STAFF, ACTING]


def test_without_oblik_staff_stays_on_position():
    assert Officials([STAFF, ACTING]).on("ЗКБзО", DAYS[0]) == [STAFF]


def test_acquaintance_sheet_lists_who_holds_the_position_on_the_br_day():
    people = [STAFF, ACTING, _person("1 рмп", "П'ЯТИЙ П'ятий П'ятович")]
    rows = [_oblik("ПЕРШИЙ Перший Першович", [100, "ВП", "ВП", 100, 100]), _oblik("П'ЯТИЙ П'ятий П'ятович", [70] * 5)]
    officials = _officials(people, rows)

    on_leave = acquaintance_people(["1 рмп", "ЗКБзО"], officials, DAYS[1])
    back = acquaintance_people(["1 рмп", "ЗКБзО"], officials, DAYS[3])

    assert [person["pib"] for person in on_leave] == ["П'ЯТИЙ П'ятий П'ятович", "ДРУГИЙ Другий Другович"]
    assert [person["pib"] for person in back] == ["П'ЯТИЙ П'ятий П'ятович", "ПЕРШИЙ Перший Першович"]


def test_absent_staff_without_acting_leaves_position_empty_and_is_reported():
    rows = [_oblik("ПЕРШИЙ Перший Першович", [100, "ВП", "ВП", 100, "ШП"])]
    officials = _officials([STAFF], rows)

    assert officials.on("ЗКБзО", DAYS[1]) == [] and officials.is_vacant("ЗКБзО", DAYS[1])
    assert officials.vacancies(DAYS) == [
        ("ЗКБзО", date(2026, 12, 2), date(2026, 12, 3), "ПЕРШИЙ Перший Першович - ВП"),
        ("ЗКБзО", date(2026, 12, 5), date(2026, 12, 5), "ПЕРШИЙ Перший Першович - ШП"),
    ]
    with_acting = _officials([STAFF, ACTING], rows)
    assert with_acting.vacancies(DAYS) == []
    assert [(short, first, last, absent, acting["pib"]) for short, first, last, absent, acting in
            with_acting.replacements(DAYS)] == [
        ("ЗКБзО", date(2026, 12, 2), date(2026, 12, 3), "ПЕРШИЙ Перший Першович - ВП", "ДРУГИЙ Другий Другович"),
        ("ЗКБзО", date(2026, 12, 5), date(2026, 12, 5), "ПЕРШИЙ Перший Першович - ШП", "ДРУГИЙ Другий Другович"),
    ]


# ---------------------------------------------------------------- ЗКБ замість КБ

DEPUTY = _person("ЗКБ", "ДЕСЯТИЙ Десятий Десятович")
DEPUTY_AS_KB = _person("КБ", "ДЕСЯТИЙ Десятий Десятович", tvo=True, position="ТВО командира батальйону")


def _battalion(kb_values, deputy_values=(100,) * 5, extra_people=(), extra_rows=()):
    rows = [_oblik("ВОСЬМИЙ Восьмий Восьмович", kb_values, position=KB),
            _oblik("ДЕСЯТИЙ Десятий Десятович", deputy_values), *extra_rows]
    return Officials([DEPUTY_AS_KB, DEPUTY, *extra_people], rows, DAYS, PRESENT, (KB, NSH), ["ЗКБ", "НШ-ЗКБ"])


def test_deputy_acting_as_commander_without_replacement_keeps_both_positions():
    """Рішення користувача 26.12.2026: ЗКБ - ТВО КБ, а замість нього нікого - його
    посада не порожня (шапка, завдання), лише підписує він уже як ТВО КБ."""
    officials = _battalion([100, "ВП", "ВП", 100, 100])

    assert officials.on("ЗКБ", DAYS[0]) == [DEPUTY]
    assert officials.on("КБ", DAYS[1]) == [DEPUTY_AS_KB]
    assert officials.on("ЗКБ", DAYS[1]) == []  # ЗКБ цього дня - ТВО командира батальйону
    assert officials.combining("ЗКБ", DAYS[1]) == [DEPUTY] and not officials.is_vacant("ЗКБ", DAYS[1])
    assert officials.combining("ЗКБ", DAYS[0]) == []
    assert officials.signs_orders(DEPUTY, DAYS[1]) and not officials.signs_orders(DEPUTY, DAYS[0])
    assert [(row["Start"], row["End"]) for row in officials.tvo_rows() if row["ПОСАДА"] == KB] == [
        (datetime(2026, 12, 2), datetime(2026, 12, 3))]
    assert [(short, first, last, absent, acting["pib"]) for short, first, last, absent, acting in
            officials.replacements(DAYS)] == [
        ("КБ", date(2026, 12, 2), date(2026, 12, 3), "ВОСЬМИЙ Восьмий Восьмович - ВП", "ДЕСЯТИЙ Десятий Десятович")]
    assert officials.own_positions(DEPUTY_AS_KB) == ["ЗКБ"]
    assert officials.vacancies(DAYS) == []
    assert officials.combinations(DAYS) == [("ЗКБ", date(2026, 12, 2), date(2026, 12, 3), DEPUTY, "КБ")]


def test_acquaintance_sheet_omits_deputy_who_signs_the_br():
    others = [_person("1 рмп", "П'ЯТИЙ П'ятий П'ятович")]
    officials = _battalion([100, "ВП", "ВП", 100, 100], extra_people=others,
                           extra_rows=[_oblik("П'ЯТИЙ П'ятий П'ятович", [70] * 5)])

    def listed(day):
        return [person["pib"] for person in acquaintance_people(["ЗКБ", "1 рмп"], officials, day)]

    assert listed(DAYS[0]) == ["ДЕСЯТИЙ Десятий Десятович", "П'ЯТИЙ П'ятий П'ятович"]
    assert listed(DAYS[1]) == ["П'ЯТИЙ П'ятий П'ятович"]  # БР від імені ЗКБ як ТВО КБ


def test_acting_who_does_not_sign_the_br_is_in_acquaintance_sheet_once():
    """Командир роти - ТВО ЗКБ без заміни в роті: БР підписує КБ, тож командир
    роти ознайомлюється - один раз, на вищій посаді, якщо вона є в шапці."""
    company = _person("1 рмп", "П'ЯТИЙ П'ятий П'ятович")
    company_as_deputy = _person("ЗКБ", "П'ЯТИЙ П'ятий П'ятович", tvo=True)
    officials = _battalion([100] * 5, deputy_values=["ВП"] * 5, extra_people=[company, company_as_deputy],
                           extra_rows=[_oblik("П'ЯТИЙ П'ятий П'ятович", [100] * 5)])

    assert officials.combinations(DAYS) == [("1 рмп", date(2026, 12, 1), date(2026, 12, 5), company, "ЗКБ")]
    assert acquaintance_people(["ЗКБ", "1 рмп"], officials, DAYS[0]) == [company_as_deputy]
    # БР «вхід вихід» лише для 1 рмп: ЗКБ у шапці немає - людина на своїй посаді.
    assert acquaintance_people(["1 рмп"], officials, DAYS[0]) == [company]


def test_officials_hint_names_who_combines_positions(capsys):
    from process_generate_br import _warn_about_officials

    _warn_about_officials(_battalion([100, "ВП", "ВП", 100, 100]), DAYS)

    out = capsys.readouterr().out
    assert "виконує обов'язки обох" in out and "ЗКБ 02.12-03.12: ДЕСЯТИЙ Десятий Десятович - ТВО КБ" in out
    assert "На посаді нікого" not in out


def test_deputy_position_has_its_own_acting_while_deputy_commands():
    acting_deputy = _person("ЗКБ", "ОДИНАДЦЯТИЙ Одинадцятий Одинадцятович", tvo=True)
    officials = _battalion([100, "ВП", "ВП", 100, 100], extra_people=[acting_deputy])

    assert officials.on("ЗКБ", DAYS[0]) == [DEPUTY]
    assert officials.on("ЗКБ", DAYS[1]) == [acting_deputy]
    assert officials.vacancies(DAYS) == [] and officials.combinations(DAYS) == []
    assert acquaintance_people(["ЗКБ"], officials, DAYS[1]) == [acting_deputy]


def test_acting_who_is_not_in_rvz_himself_does_not_act():
    officials = _battalion([100, "ВП", "ВП", 100, 100], deputy_values=[100, 100, "ВД", 100, 100])

    assert officials.on("КБ", DAYS[1]) == [DEPUTY_AS_KB]
    assert officials.on("КБ", DAYS[2]) == []  # і КБ, і його ТВО не в РВЗ
    assert officials.vacancies(DAYS) == [
        ("КБ", date(2026, 12, 3), date(2026, 12, 3), "ВОСЬМИЙ Восьмий Восьмович - ВП; ТВО ДЕСЯТИЙ Десятий Десятович - ВД"),
        ("ЗКБ", date(2026, 12, 3), date(2026, 12, 3), "ДЕСЯТИЙ Десятий Десятович - ВД"),
    ]
    # Підписує той, хто є: 03.12 - штатний (ТВО теж відсутній).
    commander_rows = [_oblik("ВОСЬМИЙ Восьмий Восьмович", [100, "ВП", "ВП", 100, 100], position=KB)]
    assert find_higher_commander(officials.tvo_rows(), commander_rows, KB, DAYS[2]) is commander_rows[0]


def test_staff_of_higher_position_is_not_acting_for_lower_one():
    chief = _person("НШ-ЗКБ", "СЬОМИЙ Сьомий Сьомович")
    chief_as_deputy = _person("ЗКБ", "СЬОМИЙ Сьомий Сьомович", tvo=True)
    officials = _battalion([100] * 5, deputy_values=["ВП"] * 5, extra_people=[chief, chief_as_deputy],
                           extra_rows=[_oblik("СЬОМИЙ Сьомий Сьомович", [100] * 5, position=NSH)])

    assert officials.on("НШ-ЗКБ", DAYS[0]) == [chief]
    assert officials.on("ЗКБ", DAYS[0]) == []
    assert officials.vacancies(DAYS)[0][3] == "ДЕСЯТИЙ Десятий Десятович - ВП; ТВО СЬОМИЙ Сьомий Сьомович - на посаді НШ-ЗКБ"


def test_without_oblik_commander_is_assumed_and_deputy_stays():
    officials = Officials([DEPUTY_AS_KB, DEPUTY], None, (), PRESENT, (KB, NSH), ["ЗКБ"])

    assert officials.on("ЗКБ", DAYS[1]) == [DEPUTY]
    assert not officials.is_vacant("КБ", DAYS[1])
    assert officials.tvo_rows() == []


def test_header_and_tasks_skip_deputies_with_nobody_that_day():
    # 02.12 ЗКБ - ТВО КБ без заміни (посада лишається), 03.12 - і сам у відпустці.
    officials = _battalion([100, "ВП", "ВП", 100, 100], deputy_values=[100, 100, "ВП", 100, 100])
    deputies = ["ЗКБ", "ЗКБзА", "НШ-ЗКБ"]  # ЗКБзА - нікого в таблиці; НШ-ЗКБ - лише в ОБЛІК (немає)

    with officials_in_use(officials):
        assert staffed(deputies, DAYS[0]) == ["ЗКБ"]
        assert staffed(deputies, "02.12.2026") == ["ЗКБ"]
        assert staffed(deputies, "03.12.2026") == []
        assert is_vacant_title("ЗКБзА (за окремим планом)", deputies, DAYS[0])
        assert not is_vacant_title("ЗКБ", deputies, DAYS[0])
        assert not is_vacant_title("ЗКБ", deputies, DAYS[1])
        assert is_vacant_title("ЗКБ", deputies, DAYS[2])
        assert not is_vacant_title("1 рмп (оборона РОП)", deputies, DAYS[1])  # підрозділ - не заступник


def test_commander_acting_days_follow_commander_statuses_in_oblik():
    commander = _oblik("ВОСЬМИЙ Восьмий Восьмович", [100, "ВП", "ВП", 100, 100], position=KB)
    acting = _person("КБ", "ШОСТИЙ Шостий Шостович", tvo=True)

    rows = _officials([acting], [commander], (KB, NSH)).tvo_rows()

    assert [(row["ПОСАДА"], row["Start"], row["End"], row["ПІБ"], row["ТВО"]) for row in rows] == [
        (KB, datetime(2026, 12, 2), datetime(2026, 12, 3), "ШОСТИЙ Шостий Шостович", True)]
    assert find_higher_commander(rows, [commander], KB, DAYS[1])["ПІБ"] == "ШОСТИЙ Шостий Шостович"
    assert find_higher_commander(rows, [commander], KB, DAYS[3]) is commander
    periods = get_tvo_commander_periods(rows, KB, DAYS[0], DAYS[-1])
    assert periods == [{"pib": "ШОСТИЙ ШОСТИЙ ШОСТОВИЧ", "start": date(2026, 12, 2), "end": date(2026, 12, 3)}]


def test_acting_continues_past_the_month_when_commander_is_absent_on_its_last_day():
    commander = _oblik("ВОСЬМИЙ Восьмий Восьмович", ["ВП", 100, 100, "ВП", "ВП"], position=KB)
    acting = _person("КБ", "ШОСТИЙ Шостий Шостович", tvo=True)

    rows = _officials([acting], [commander], (KB, NSH)).tvo_rows()

    assert [(row["Start"], row["End"]) for row in rows] == [(BEGINNING, datetime(2026, 12, 1)),
                                                            (datetime(2026, 12, 4), FOREVER)]
    # Рапорт, підписаний уже в січні, підписує ТВО.
    assert find_higher_commander(rows, [commander], KB, datetime(2027, 1, 5))["ПІБ"] == "ШОСТИЙ Шостий Шостович"


def test_chief_staff_found_by_table_row_and_by_position_in_oblik():
    chief = _oblik("СЬОМИЙ Сьомий Сьомович", [100, 100, "ВД", 100, 100], position=NSH)
    people = [_person("НШ-ЗКБ", "СЬОМИЙ Сьомий Сьомович"),
              _person("НШ-ЗКБ", "ДЕВ'ЯТИЙ Дев'ятий Дев'ятович", tvo=True, rank="лейтенант")]

    rows = tvo_rows(people, [chief], KB, NSH, present_statuses=PRESENT)

    assert [(row["ПОСАДА"], row["Start"], row["End"]) for row in rows] == [
        (NSH, datetime(2026, 12, 3), datetime(2026, 12, 3))]


def test_commander_without_staff_in_oblik_has_acting_for_good():
    acting = _person(initials(constants.HIGHER_COMMANDER_TITLE), "ШОСТИЙ Шостий Шостович", tvo=True)
    rows = [_oblik("СТРІЛЕЦЬ Стрілець Стрілецьович", [100] * 5)]

    tvo = tvo_rows([acting], rows, constants.HIGHER_COMMANDER_TITLE, constants.COMMANDER_TITLE, present_statuses=PRESENT)

    assert [(row["Start"], row["End"]) for row in tvo] == [(BEGINNING, FOREVER)]
    validate_battalion_commander_exists(rows, "ОБЛІК.xlsx", tvo)
    with pytest.raises(ValueError, match="«ТВО» - Так"):
        validate_battalion_commander_exists(rows, "ОБЛІК.xlsx", [])


def test_former_tvo_sheet_in_oblik_gets_a_yellow_hint(tmp_path, monkeypatch, capsys):
    from openpyxl import Workbook

    import user_input

    path = tmp_path / "ОБЛІК.xlsx"
    workbook = Workbook()
    workbook.active.title = "Табель"
    workbook.save(path)
    monkeypatch.setattr(user_input, "_oblik_path", lambda: str(path))
    user_input._warn_former_tvo_sheet()
    assert capsys.readouterr().out == ""

    workbook.create_sheet("ТВО")
    workbook.save(path)
    user_input._warn_former_tvo_sheet()
    assert "аркуш «ТВО» - програма його більше не читає" in capsys.readouterr().out


def test_documents_leave_out_deputies_with_nobody(monkeypatch):
    from docx import Document

    import formatting.docx_utils as docx_utils_module
    import generators.generate_br_save_army as save_module
    import generators.generate_documents_br_weekly_task as weekly_module

    # У спільному прогоні всіх проєктів кореневий conftest.py перед тестами
    # цього проєкту вивантажує generators/ і content/ з sys.modules, тож імпорт
    # вище вантажить generators/ удруге - з ІНШОЮ копією content.officials, ніж
    # та, у яку пише officials_in_use (імпортований угорі файлу). Тут усі
    # читають посади з тієї самої копії, що й officials_in_use.
    monkeypatch.setattr(docx_utils_module, "staffed", staffed)
    monkeypatch.setattr(save_module, "staffed", staffed)
    monkeypatch.setattr(weekly_module, "is_vacant_title", is_vacant_title)

    deputies = ["ЗКБ", "ЗКБзА", "НШ-ЗКБ"]
    monkeypatch.setattr(docx_utils_module, "SEQUENCE_HIGHER_COMMANDER", deputies)
    monkeypatch.setattr(docx_utils_module, "SEQUENCE", ["1 рмп"])
    monkeypatch.setattr(save_module, "SEQUENCE_HIGHER_COMMANDER", deputies)
    monkeypatch.setattr(weekly_module, "SEQUENCE_HIGHER_COMMANDER", deputies)
    monkeypatch.setattr(weekly_module, "TASK_ORDER_VARIANTS", [[
        ("1 рмп (оборона РОП)", "Обороняти РОП."), ("ЗКБ", "Організувати взаємодію."), ("ЗКБзА", "Перевірити озброєння.")]])
    monkeypatch.setattr(weekly_module, "get_bat_period_and_variant", lambda col_name, numbers: ("01.12-07.12.2026", 0))

    def texts(day, build):
        doc = Document()
        build(doc, day)
        return [paragraph.text for paragraph in doc.paragraphs if paragraph.text.strip()]

    with officials_in_use(_battalion([100, "ВП", "ВП", 100, 100], deputy_values=[100, 100, "ВП", 100, 100])):
        assert texts(DAYS[0], lambda doc, day: docx_utils_module.add_recipients_preamble(doc, day=day)) == [
            "ЗКБ", "КОМАНДИРУ 1 рмп"]
        # 02.12 ЗКБ - ТВО командира батальйону без заміни: обов'язки обох посад.
        assert texts(DAYS[1], lambda doc, day: docx_utils_module.add_recipients_preamble(doc, day=day)) == [
            "ЗКБ", "КОМАНДИРУ 1 рмп"]
        # 03.12 ЗКБ у відпустці, ТВО немає: на його посаді нікого.
        assert texts(DAYS[2], lambda doc, day: docx_utils_module.add_recipients_preamble(doc, day=day)) == [
            "КОМАНДИРУ 1 рмп"]
        assert texts(DAYS[0], save_module.generate_main_content)[0] == "ЗКБ"
        assert texts(DAYS[1], save_module.generate_main_content)[0] == "ЗКБ"
        assert not texts(DAYS[2], save_module.generate_main_content)[0].startswith("ЗКБ")
        weekly_first = texts(DAYS[0], weekly_module.generate_order_section)
        weekly_combined = texts(DAYS[1], weekly_module.generate_order_section)
        weekly_second = texts(DAYS[2], weekly_module.generate_order_section)
    # ЗКБзА - нікого в таблиці: завдання не ставиться ніколи; ЗКБ - поки є кому виконувати.
    assert "ЗКБ. Організувати взаємодію." in weekly_combined
    assert "1 рмп (оборона РОП). Обороняти РОП." in weekly_first and "ЗКБ. Організувати взаємодію." in weekly_first
    assert not any(line.startswith("ЗКБзА") for line in weekly_first)
    assert "1 рмп (оборона РОП). Обороняти РОП." in weekly_second
    assert not any(line.startswith("ЗКБ") for line in weekly_second)


def test_weekly_log_war_extract_leaves_out_deputies_with_nobody_on_the_order_day(monkeypatch):
    """Витяг з ЖБД - ті самі завдання, що й у ЗАВДАННЯ; пункт 6 звітує про
    попередній БР, тож посади - на день того БР, а не витягу."""
    from docx import Document

    import generators.generate_documents_combat_log_extract_war_every_week as extract_module

    week = {"01.12.2026": {"бат": "1"}, "03.12.2026": {"бат": "2"}}
    monkeypatch.setattr(extract_module, "is_vacant_title", is_vacant_title)
    monkeypatch.setattr(extract_module, "SEQUENCE_HIGHER_COMMANDER", ["ЗКБ", "ЗКБзА"])
    monkeypatch.setattr(extract_module, "NUMBER_OF_DOCUMENTS_BRS_EVERY_WEEK", week)
    monkeypatch.setattr(extract_module, "get_number_br", lambda day, *a: {"брг": "1", **week.get(day, {})})
    monkeypatch.setattr(extract_module, "TASK_ORDER_VARIANTS", [[
        ("1 рмп (оборона РОП)", "Обороняти РОП."), ("ЗКБ", "Організувати взаємодію."), ("ЗКБзА", "Перевірити озброєння.")]])

    doc = Document()
    # 01.12 ЗКБ на посаді, 03.12 - у відпустці без ТВО; ЗКБзА в таблиці немає.
    with officials_in_use(_battalion([100] * 5, deputy_values=[100, 100, "ВП", 100, 100])):
        extract_module.generate_main_combat_log_extract_war_every_week(doc, "03.12.2026")

    point_5, point_6 = doc.tables[-1].cell(1, 1).text.split("6. Відомості про виконання")
    assert "1 рмп (оборона РОП)." in point_5 and "ЗКБ. " not in point_5
    assert "1 рмп (оборона РОП)." in point_6 and "ЗКБ. " in point_6
    assert "ЗКБзА" not in point_5 + point_6
