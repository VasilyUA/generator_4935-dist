from datetime import date, datetime

import pytest
from book61_fixtures import write_full_book61
from ppp_fixtures import write_ppp_book

from constants import ADDON_PPP_KIND
from content import addon_reader, ppp_reader
from generators import check_addon_mismatches as cam

_FIRST = "ПЕРШИЙ Перший Перший"
_SECOND = "ДРУГИЙ Другий Другий"
_TODAY = date(2026, 12, 8)


def _records(path, today=_TODAY):
    return ppp_reader.read_period_records(path, "ОБЛІК ППП", today=today)


def _rules(records):
    return [(record["source_sheet"], record["ppp_rule"]) for record in records]


# --- впізнавання книги ------------------------------------------------------------

def test_book_is_recognized_by_its_sheets_and_name_header(tmp_path):
    assert ppp_reader.is_ppp_book(write_ppp_book(tmp_path / "будь-яка назва.xlsx"))


@pytest.mark.parametrize("sheet", ["СЗЧ", "СТЯГНЕНЯ", "ЗНИКЛІ БЕЗВІСТІ", "ТРАМИ-ПОРАНЕННЯ"])
def test_book_without_one_of_the_main_sheets_is_not_recognized(tmp_path, sheet):
    """Без такого аркуша частина звірки тихо зникла б - краще "не розпізнано"."""
    assert not ppp_reader.is_ppp_book(write_ppp_book(tmp_path / "ППП.xlsx", without=(sheet,)))


def test_book_without_the_misc_sheet_is_still_recognized(tmp_path):
    assert ppp_reader.is_ppp_book(write_ppp_book(tmp_path / "ППП.xlsx", without=("РІЗНЕ",)))


def test_book61_and_files_that_are_not_books_are_not_ppp(tmp_path):
    broken = tmp_path / "не книга.xlsx"
    broken.write_text("текст", encoding="utf-8")

    assert not ppp_reader.is_ppp_book(write_full_book61(tmp_path / "book61.xlsm", {}))
    assert not ppp_reader.is_ppp_book(str(broken))


def test_ppp_book_is_read_without_the_slow_ordinary_opening(tmp_path, monkeypatch):
    """Реальна книга відкривалась звичайним способом 47 с (мільйони порожніх
    клітинок з оформленням) і після цього була "не розпізнано"."""
    path = write_ppp_book(tmp_path / "ОБЛІК ППП.xlsx", {"СЗЧ": [{"pib": _FIRST, "report": "1кп 14.11.2026"}]})

    def slow_open(_path):
        raise AssertionError("ОБЛІК ППП не відкривається звичайним способом")

    monkeypatch.setattr(addon_reader, "load_addon_workbook", slow_open)
    addon = cam._read_addon(path)

    assert addon.kind == ADDON_PPP_KIND
    assert _rules(addon.records) == [("СЗЧ", "szch")]


# --- дата події й повернення ------------------------------------------------------

def test_event_is_the_earliest_plausible_date_of_the_row(tmp_path):
    """Описки року ("2062", "29.70.2024") і дата до _EARLIEST_YEAR мовчки
    пропускаються: у рядку є й правильна дата."""
    path = write_ppp_book(tmp_path / "ППП.xlsx", {"СЗЧ": [
        {"pib": _FIRST, "report": "31047 14.11.2026", "order": datetime(2026, 11, 16),
         "result": "65-ОД 29.70.2024, 12-ОД 01.01.2019, 13-ОД 20.11.2062"},
    ]})

    (record,) = _records(path)

    assert (record["start_date"], record["end_date"]) == (date(2026, 11, 14), None)


def test_row_without_a_plausible_date_or_name_gives_no_record(tmp_path):
    path = write_ppp_book(tmp_path / "ППП.xlsx", {"СЗЧ": [
        {"pib": _FIRST, "report": "рапорт 05.07.2062"},
        {"pib": None, "report": "рапорт 14.11.2026"},
    ]})

    assert _records(path) == []


def test_return_date_ends_szch_and_missing_records(tmp_path):
    path = write_ppp_book(tmp_path / "ППП.xlsx", {
        "СЗЧ": [{"pib": _FIRST, "report": "1кп 14.11.2026", "return": "доповідь 2кп 21.11.2026"}],
        "ЗНИКЛІ БЕЗВІСТІ": [
            {"pib": _SECOND, "report": "3кп 02.08.2024", "return": "встан. місцезнаходження 03.12.2026"},
            # Дата раніше за подію - не повернення.
            {"pib": _FIRST, "report": "4кп 10.11.2026", "return": "див. рапорт 01.11.2026"},
        ],
    })

    records = {(record["source_sheet"], record["pib_raw"]): record for record in _records(path)}

    assert records[("СЗЧ", _FIRST)]["end_date"] == date(2026, 11, 21)
    assert records[("ЗНИКЛІ БЕЗВІСТІ", _SECOND)]["start_date"] == date(2024, 8, 2)
    assert records[("ЗНИКЛІ БЕЗВІСТІ", _SECOND)]["end_date"] == date(2026, 12, 3)
    assert records[("ЗНИКЛІ БЕЗВІСТІ", _FIRST)]["end_date"] is None
    assert {record["status"] for record in records.values()} == {"СЗЧ", "БЗ"}


# --- правила рядків --------------------------------------------------------------

@pytest.mark.parametrize("info, combat", [
    ("поранення", True),
    ("бойове травмування", True),
    ("бойове трвамування", True),  # описка в реальній книзі
    ("травмування", False),
    ("травмування у відпустці", False),
    ("отруєння", False),
    ("бойове травмування не підтвердилось", False),
])
def test_injury_sheet_gives_a_record_only_for_combat_injuries(tmp_path, info, combat):
    path = write_ppp_book(tmp_path / "ППП.xlsx", {"ТРАМИ-ПОРАНЕННЯ": [
        {"pib": _FIRST, "report": "736кп 11.06.2026", "info": info},
    ]})

    assert _rules(_records(path)) == ([("ТРАМИ-ПОРАНЕННЯ", "combat")] if combat else [])


@pytest.mark.parametrize("punishment, alcohol", [
    ("СУВОРА ДОГАНА, вживання спиртних напоїв", True),
    ("перебування в стані алкогольного сп’яніння", True),  # інший апостроф
    ("перебування в стані сп'яніння", True),
    ("у нетверезому стані", True),
    ("вживання наркотичних засобів", True),
    ("ДОГАНА, порушення вимог статуту", False),
])
def test_alcohol_and_drugs_on_the_discipline_sheet(tmp_path, punishment, alcohol):
    path = write_ppp_book(tmp_path / "ППП.xlsx", {"СТЯГНЕНЯ": [
        {"pib": _FIRST, "report": "1кп 14.11.2026", "order": "2797-АгД 22.11.2026", "punishment": punishment},
    ]})

    records = _records(path)

    assert _rules(records) == ([("СТЯГНЕНЯ", "alcohol")] if alcohol else [])
    assert all(record["status"] == "Задув." and record["start_date"] == date(2026, 11, 14) for record in records)


def test_alcohol_on_other_sheets_is_not_an_alcohol_record(tmp_path):
    """Алкоголь - лише з аркушів стягнень і "РІЗНЕ"; рядок СЗЧ дає лише СЗЧ."""
    path = write_ppp_book(tmp_path / "ППП.xlsx", {"СЗЧ": [
        {"pib": _FIRST, "report": "1кп 14.11.2026 (у стані алкогольного сп'яніння)"},
    ]})

    assert _rules(_records(path)) == [("СЗЧ", "szch")]


def test_arrest_is_found_on_any_sheet_beside_the_sheet_rule(tmp_path):
    path = write_ppp_book(tmp_path / "ППП.xlsx", {
        "СТЯГНЕНЯ": [{"pib": _FIRST, "report": "1кп 14.11.2026", "punishment": "арешт на гауптвахті"}],
        "РІЗНЕ": [{"pib": "обрано запобіжний захід - тримання під вартою матросу ДРУГОМУ Другому Другому",
                   "report": "2кп 15.11.2026"}],
        "ЗНИКЛІ БЕЗВІСТІ": [{"pib": _SECOND, "report": "3кп 16.11.2026", "return": "заарештований 20.11.2026"}],
    })

    assert sorted(_rules(_records(path))) == sorted([
        ("СТЯГНЕНЯ", "arrest"), ("РІЗНЕ", "arrest"), ("ЗНИКЛІ БЕЗВІСТІ", "missing"), ("ЗНИКЛІ БЕЗВІСТІ", "arrest"),
    ])


def test_misc_sheet_names_are_sentences(tmp_path):
    """На аркуші "РІЗНЕ" в колонці ПІБ - речення з ПІБ у будь-якому відмінку."""
    text = "Розслідування по факту керування автомобілем в стані алкогольного сп'яніння матросом ДРУГИМ Другим Другим"
    path = write_ppp_book(tmp_path / "ППП.xlsx", {"РІЗНЕ": [{"pib": text, "report": "5132кп 25.08.2026"}]})

    (record,) = _records(path)

    assert (record["ppp_rule"], record["free_text"], record["pib_raw"]) == ("alcohol", True, text)


# --- швидке читання ---------------------------------------------------------------

def test_reading_stops_after_many_empty_rows(tmp_path):
    """У реальній книзі після даних - мільйони порожніх рядків з оформленням:
    аркуш читається лише до 200 порожніх рядків поспіль."""
    near = write_ppp_book(tmp_path / "близько.xlsx", {"СЗЧ": [{"pib": _FIRST, "report": "1кп 14.11.2026"}]},
                          styled_empty_rows=50, rows_after_gap={"СЗЧ": [{"pib": _SECOND, "report": "2кп 15.11.2026"}]})
    far = write_ppp_book(tmp_path / "далеко.xlsx", {"СЗЧ": [{"pib": _FIRST, "report": "1кп 14.11.2026"}]},
                         styled_empty_rows=250, rows_after_gap={"СЗЧ": [{"pib": _SECOND, "report": "2кп 15.11.2026"}]})

    assert [record["pib_raw"] for record in _records(near)] == [_FIRST, _SECOND]
    assert [record["pib_raw"] for record in _records(far)] == [_FIRST]


# --- ПІБ у реченні ----------------------------------------------------------------

@pytest.mark.parametrize("text, expected", [
    ("керування в стані сп'яніння матросом ДРУГИМ Другим Другим", _SECOND),
    ("щодо старшого матроса ДРУГОГО Другого Другого", _SECOND),
    ("матрос ДРУГИЙ Другий Другий", _SECOND),
    ("матрос П’ЯТИМ П’ятим П’ятим", "П'ЯТИЙ П'ятий П'ятий"),  # інший апостроф
    ("побиття матросом ДРУГИМ Другим Другим матроса ПЕРШОГО Першого Першого", None),  # двоє людей
    ("втрата майна, гусеничний всюдихід", None),
    ("матрос ДРУГИЙ Перший Другий", None),  # інше ім'я
])
def test_name_in_a_sentence_is_found_in_any_case(text, expected):
    roster = [_FIRST, _SECOND, "П'ЯТИЙ П'ятий П'ятий"]

    assert ppp_reader.roster_name_in_text(text, roster) == expected
