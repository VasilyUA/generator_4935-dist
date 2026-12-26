"""Останній день попереднього місяця - колонка 30.11 в ОБЛІК.xlsx за грудень.

РЕГРЕСІЯ (виявлено користувачем 26.12.2026): програма читала лише колонки
обраного місяця, тож у витязі з ЖБД за 01.12 пункт 6 (хто виконував БР за 30.11)
був без людей, хоч у ОБЛІК.xlsx вони є. З тієї самої причини в рапорті не діяли
правила про повернення з СЗЧ 1-го числа й "Задув." наприкінці минулого місяця.
Усі ПІБ і назви - вигадані."""
import sys
from datetime import datetime
from pathlib import Path

import pytest
from openpyxl import Workbook

sys.path.append(str(Path(__file__).resolve().parent.parent))

import constants
import content.br_general_catalog as catalog_module
import content.money_report_helpers as mrh
import formatting.docx_utils as docx_utils_module
import generators.generate_extract_log_war_general_br_every_day as extract_module
import process_generate_br as process_module
import user_input
from content.officials import officials_for
from helpers_for_TEST_WORK import read_docx_text
from run_mode_prompt import RUN_MODE_BR_ONLY, RUN_MODE_REPORT_ONLY
from utils.date_utils import last_day_of_previous_month
from utils.excel_reader import detect_personel_list_columns_letters, read_datafile, read_optional_pridani_sheet

NOV_30, DEC_1, DEC_2 = datetime(2026, 11, 30), datetime(2026, 12, 1), datetime(2026, 12, 2)
LABELS = ["ПІДРОЗДІЛ", "ПОСАДА", "ЗВАННЯ", "ПІБ"]
COMMANDER_TITLE, CHIEF_TITLE = "Командир батальйону", "Начальник штабу"
COMMANDER = ["Підрозділ 1", COMMANDER_TITLE, "підполковник", "ПЕРШИЙ Перший Першович", 100, 100, 100]
CHIEF = ["Підрозділ 1", CHIEF_TITLE, "майор", "ДРУГИЙ Другий Другович", 100, 100, 100]
ONLY_NOVEMBER = ["Підрозділ 2", "Стрілець", "солдат", "ТРЕТІЙ Третій Третьович", 170, 30, 30]
ONLY_DECEMBER = ["Підрозділ 2", "Стрілець", "матрос", "ЧЕТВЕРТИЙ Четвертий Четвертович", 30, 100, 100]
SZCH_IN_DECEMBER = ["Підрозділ 2", "Стрілець", "сержант", "П'ЯТИЙ П'ятий П'ятович", 100, 100, "СЗЧ"]
ROSTER = [COMMANDER, CHIEF, ONLY_NOVEMBER, ONLY_DECEMBER, SZCH_IN_DECEMBER]
NUMBERS = {"30.11.2026": {"бат": "517", "брг": "1"}, "01.12.2026": {"бат": "521", "брг": "2"},
           "02.12.2026": {"бат": "524", "брг": "3"}}


def _book(path, rows=ROSTER, days=(NOV_30, DEC_1, DEC_2), pridani=()):
    """ОБЛІК.xlsx: аркуш "Табель" (рядки - значення трьох днів, з них лише days) і,
    якщо є, аркуш "ПРИДАНІ"."""
    kept = [index for index, day in enumerate((NOV_30, DEC_1, DEC_2)) if day in days]
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Табель"
    sheet.append([*LABELS, *days])
    for row in rows:
        sheet.append([*row[:4], *(row[4 + index] for index in kept)])
    if pridani:
        sheet = workbook.create_sheet("ПРИДАНІ")
        for row in pridani:
            sheet.append(row)
    workbook.save(path)
    return str(path)


def _letters(path):
    return detect_personel_list_columns_letters(path, "Табель", 12, 2026)


def _gather(monkeypatch, path, yes=(), numbers=None, run_mode=RUN_MODE_BR_ONLY):
    """gather_inputs() на книзі path: "Так" - лише на питання, де є текст з yes."""
    monkeypatch.setattr(user_input, "PERSONEL_LIST_FILE_NAME", path)
    monkeypatch.setattr(user_input, "PERSONEL_LIST_SHEET_NAME", "Табель")
    monkeypatch.setattr(user_input, "PERSONEL_LIST_COLUMNS_LETTERS", _letters(path))
    monkeypatch.setattr(user_input, "MONTH", "12")
    monkeypatch.setattr(user_input, "YEAR", "2026")
    monkeypatch.setattr(user_input, "HIGHER_COMMANDER_TITLE", COMMANDER_TITLE)
    monkeypatch.setattr(user_input, "NUMBER_OF_DOCUMENTS_BRS_EVERY_DAY", NUMBERS if numbers is None else numbers)
    monkeypatch.setattr(user_input, "officials_for", lambda rows, columns: officials_for(rows, columns, people=[]))
    monkeypatch.setattr(user_input, "validate_battalion_commander_exists", lambda *a: None)
    monkeypatch.setattr(user_input, "validated_ksp", lambda *a: ("НАЗВА", "36T TT 12345 67890"))
    monkeypatch.setattr(user_input, "_ask_text_variants", lambda run_mode: (1, 0))
    monkeypatch.setattr(user_input, "_ask_yes_no", lambda message, default: any(text in message for text in yes))
    return user_input.gather_inputs(run_mode=run_mode)


# ---------------------------------------------------------------- читання


@pytest.mark.parametrize("month, year, expected", [
    ("12", "2026", datetime(2026, 11, 30)), ("01", "2027", datetime(2026, 12, 31)), (3, 2028, datetime(2028, 2, 29)),
])
def test_last_day_of_previous_month(month, year, expected):
    assert last_day_of_previous_month(month, year) == expected


def test_reader_keeps_the_day_in_rows_but_not_among_the_days_of_the_month(tmp_path):
    path = _book(tmp_path / "ОБЛІК.xlsx")

    data = read_datafile(path, "Табель", _letters(path), reference_day=NOV_30)

    assert [row[NOV_30] for row in data["rows"]] == [100, 100, 170, 30, 100]
    assert [row[DEC_1] for row in data["rows"]] == [100, 100, 30, 100, 100]
    assert data["columns"] == [*LABELS, DEC_1, DEC_2]  # БР і рапорт - лише за грудень
    assert NOV_30 not in read_datafile(path, "Табель", _letters(path))["rows"][0]


def test_reader_without_the_column_reads_the_month_as_usual(tmp_path):
    path = _book(tmp_path / "ОБЛІК.xlsx", days=(DEC_1, DEC_2))

    data = read_datafile(path, "Табель", _letters(path), reference_day=NOV_30)

    assert data["columns"] == [*LABELS, DEC_1, DEC_2]
    assert NOV_30 not in data["rows"][0]


def test_attached_people_have_the_day_too(tmp_path):
    header = ["ПРИДАНИЙ ДО", "ВІЙСЬКОВЕ ЗВАННЯ", "ПІБ"]
    path = _book(tmp_path / "ОБЛІК.xlsx",
                 pridani=[[*header, NOV_30, DEC_1], ["Підрозділ 2", "солдат", "ШОСТИЙ Шостий Шостович", 70, 30]])

    [row] = read_optional_pridani_sheet(path, "ПРИДАНІ", "12", "2026")

    assert (row[NOV_30], row[DEC_1]) == (70, 30)
    # Самого лише 30.11 мало: приданих за грудень у такому аркуші немає.
    alone = _book(tmp_path / "ОБЛІК 2.xlsx",
                  pridani=[[*header, NOV_30], ["Підрозділ 2", "солдат", "ШОСТИЙ Шостий Шостович", 70]])
    assert read_optional_pridani_sheet(alone, "ПРИДАНІ", "12", "2026") == []


# ---------------------------------------------------------------- пункт 6 витягу за 1-ше число


@pytest.fixture
def extracts(monkeypatch, tmp_path):
    """Запуск від ОБЛІК.xlsx до витягів з ЖБД (gather_inputs -> process_generate_br,
    як в index.py): extracts(книга, "Так" на питання) -> {день: (пункт 5, пункт 6)}."""
    folder = tmp_path / "logwar"
    folder.mkdir()
    for name in ("create_or_clear_output_directory", "generate_documents_br_general", "generate_documents_br_save"):
        monkeypatch.setattr(process_module, name, lambda *a, **kw: None)
    monkeypatch.setattr(process_module, "write_launcher", lambda folder: "")
    monkeypatch.setattr(process_module, "officials_for", lambda rows, columns: officials_for(rows, columns, people=[]))
    monkeypatch.setattr(process_module, "missing_recipients", lambda *a: [])
    monkeypatch.setattr(process_module, "MONTH", "12")
    monkeypatch.setattr(process_module, "YEAR", "2026")
    monkeypatch.setattr(process_module, "HIGHER_COMMANDER_TITLE", COMMANDER_TITLE)
    monkeypatch.setattr(process_module, "COMMANDER_TITLE", CHIEF_TITLE)
    monkeypatch.setattr(process_module, "NUMBER_OF_DOCUMENTS_BRS_EVERY_DAY", NUMBERS)
    monkeypatch.setattr(process_module, "NUMBER_OF_DOCUMENTS_BRS_EVERY_WEEK", {})
    monkeypatch.setattr(catalog_module, "SECTION_LISTS", {"підрозділ1": [], "підрозділ2": []})
    monkeypatch.setattr(extract_module, "NUMBER_OF_DOCUMENTS_BRS_EVERY_DAY", NUMBERS)
    monkeypatch.setattr(extract_module, "PARAGRAPH_MAP", {"підрозділ1": "Перший - виконати.", "підрозділ2": "Другий - виконати."})
    monkeypatch.setattr(extract_module, "PARAGRAPH_MAP_FOR_EXTRACT",
                        {"підрозділ1": "Перший - виконав.", "підрозділ2": "Другий - виконав."})
    monkeypatch.setattr(docx_utils_module, "OUTPUT_DIR_COMBAT_LOG_EXTRACT_WAR", str(folder))

    def run(path, yes=()):
        inputs = _gather(monkeypatch, path, yes)
        process_module.process_generate_br(
            inputs.column_names_personel, inputs.rows_with_data, inputs.rows_with_tvo_data, inputs.city,
            inputs.coordinates, inputs.rows_with_pridani_sheet_data, entry_exit=inputs.entry_exit,
        )
        points = {}
        for file in folder.iterdir():
            text = read_docx_text(str(file))
            points[file.name.split()[-2]] = tuple(
                text.split("5. Рішення командира", 1)[1].split("6. Відомості про виконання", 1))
        return points

    return run


def test_first_day_extract_names_people_of_the_previous_month(extracts, tmp_path):
    points = extracts(_book(tmp_path / "ОБЛІК.xlsx"))

    assert sorted(points) == ["01.12.2026", "02.12.2026"]  # за 30.11 документів немає
    today, done = points["01.12.2026"]
    assert "№517 від 30.11.2026 підрозділи батальйону здійснили:" in done
    assert "Другий - виконав. солдат ТРЕТІЙ Третій Третьович; сержант П'ЯТИЙ П'ятий П'ятович;" in done
    assert "Перший - виконав. майор ДРУГИЙ Другий Другович;" in done
    assert "ЧЕТВЕРТИЙ" not in done and "ПЕРШИЙ Перший" not in done  # 30.11 - не на позиціях; підписує БР
    assert "ЧЕТВЕРТИЙ" in today and "ТРЕТІЙ" not in today


def test_person_absent_since_this_month_stays_only_in_the_previous_order(extracts, tmp_path):
    """Пішов у СЗЧ у грудні: у грудневих БР його немає, а в БР за 30.11 він ще був."""
    points = extracts(_book(tmp_path / "ОБЛІК.xlsx"))

    assert "П'ЯТИЙ" in points["01.12.2026"][1]
    assert "П'ЯТИЙ" not in points["01.12.2026"][0]
    assert "П'ЯТИЙ" not in "".join(points["02.12.2026"])


def test_attached_people_are_named_when_added(extracts, tmp_path):
    path = _book(tmp_path / "ОБЛІК.xlsx", pridani=[
        ["ПРИДАНИЙ ДО", "ВІЙСЬКОВЕ ЗВАННЯ", "ПІБ", NOV_30, DEC_1], ["Підрозділ 2", "солдат", "ШОСТИЙ Шостий Шостович", 70, 30],
    ])

    assert "солдат ШОСТИЙ Шостий Шостович;" in extracts(path, yes=("ПРИДАНІ",))["01.12.2026"][1]


# ---------------------------------------------------------------- підказка, коли колонки немає


def _hint(capsys):
    return [line for line in capsys.readouterr().out.splitlines() if "немає даних за 30.11.2026" in line]


def test_missing_column_is_explained_once(monkeypatch, tmp_path, capsys):
    path = _book(tmp_path / "ОБЛІК.xlsx", days=(DEC_1, DEC_2))

    _gather(monkeypatch, path)

    [line] = _hint(capsys)
    assert line.startswith("\x1b[33m")  # жовтим
    assert "у витязі з ЖБД за 01.12.2026 пункт 6 буде без людей" in line and "вхід вихід" not in line
    assert "Додайте колонку 30.11.2026 і згенеруйте документи ще раз." in line


def test_missing_column_matters_for_entry_exit_orders_too(monkeypatch, tmp_path, capsys):
    path = _book(tmp_path / "ОБЛІК.xlsx", days=(DEC_1, DEC_2))
    monkeypatch.setattr(user_input, "_update_tasks_from_signal_if_requested", lambda *a: None)

    _gather(monkeypatch, path, yes=("на вхід/вихід",))

    [line] = _hint(capsys)
    assert "пункт 6 буде без людей, а БР «вхід вихід» за 30.11.2026 не буде." in line


@pytest.mark.parametrize("days, numbers, run_mode", [
    ((NOV_30, DEC_1, DEC_2), NUMBERS, RUN_MODE_BR_ONLY),  # дані є
    ((DEC_1, DEC_2), {"30.11.2026": {"бат": ""}}, RUN_MODE_BR_ONLY),  # номера БР за 30.11 немає - пункт 6 порожній («...»)
    ((DEC_1, DEC_2), NUMBERS, RUN_MODE_REPORT_ONLY),  # витягів не буде
])
def test_no_needless_hint(monkeypatch, tmp_path, capsys, days, numbers, run_mode):
    monkeypatch.setattr(user_input, "_prepare_changes_if_requested", lambda run_mode: [])

    _gather(monkeypatch, _book(tmp_path / "ОБЛІК.xlsx", days=days), numbers=numbers, run_mode=run_mode)

    assert _hint(capsys) == []


# ---------------------------------------------------------------- рапорт


def _person(pib, *values):
    return {"ПІДРОЗДІЛ": "Підрозділ 2", "ПОСАДА": "Стрілець", "ЗВАННЯ": "солдат", "ПІБ": pib,
            **dict(zip((NOV_30, DEC_1, DEC_2), values))}


def test_with_reference_day_adds_only_the_day_before_the_month():
    assert mrh.with_reference_day([DEC_1, DEC_2]) == [NOV_30, DEC_1, DEC_2]
    assert mrh.with_reference_day([NOV_30, DEC_1, DEC_2]) == [NOV_30, DEC_1, DEC_2]
    assert mrh.with_reference_day([DEC_2]) == [NOV_30, DEC_2]


def test_status_of_this_month_is_more_important_than_of_the_previous_one():
    """"Задув." 30.11, а СЗЧ - уже в грудні: у "NOT_PAID" місяць позначено СЗЧ."""
    [row] = mrh._blank_non_szch_days_for_szch_started_this_month([_person("СЬОМИЙ Сьомий", "Задув.", 100, "СЗЧ")],
                                                                [NOV_30, DEC_1, DEC_2])

    assert (row[DEC_1], row[DEC_2]) == ("СЗЧ", "СЗЧ")


def test_report_knows_who_came_into_the_month_from_szch(tmp_path, monkeypatch, capsys):
    """Дні рапорту - лише грудень, а 30.11 - у рядках: повернувся з СЗЧ 01.12 - місяць
    не оплачується; "Задув." лише 30.11 - оплачується, але з попередженням."""
    import generators.generate_report_for_get_money as report_module

    monkeypatch.setattr(report_module, "OUTPUT_DIR", str(tmp_path))
    monkeypatch.setattr(report_module, "finalize_report_sheet_count", lambda path, **_kwargs: None)
    seen = {}
    build = report_module._build_categories
    monkeypatch.setattr(report_module, "_build_categories",
                        lambda rows, *a, **kw: seen.update({row["ПІБ"]: row for row in rows}) or build(rows, *a, **kw))
    tvo = [{"ПОСАДА": constants.HIGHER_COMMANDER_TITLE, "ТВО": True, "Start": "01.01.2020", "End": "31.12.2030",
            "ЗВАННЯ": "підполковник", "ПІБ": "ПЕРШИЙ Перший Першович"}]
    returned = {**_person("ВОСЬМИЙ Восьмий", "СЗЧ", 100, 100), "ПІДСТАВИ ДЛЯ НЕ ВИПЛАТИ": "Довідка №1 від 01.12.2026"}
    people = [returned, _person("ДЕВ'ЯТИЙ Дев'ятий", "Задув.", 100, 100), _person("ДЕСЯТИЙ Десятий", 100, 100, 100)]

    path = report_module.process_generate_report_for_get_money(people, tvo, [*LABELS, DEC_1, DEC_2])

    assert [seen["ВОСЬМИЙ Восьмий"][day] for day in (DEC_1, DEC_2)] == ["СЗЧ", "СЗЧ"]
    assert [seen["ДЕВ'ЯТИЙ Дев'ятий"][day] for day in (DEC_1, DEC_2)] == [100, 100]
    assert path and "01.12.2026-02.12.2026" in path  # 30.11 у період рапорту не входить
    assert read_docx_text(path).count("ВОСЬМИЙ Восьмий") == 1
    out = capsys.readouterr().out
    assert "ДЕВ'ЯТИЙ Дев'ятий: «Задув.» у минулому місяці (30.11.2026) - цей місяць оплачується" in out
    assert out.count("у минулому місяці") == 1


def test_commander_report_knows_it_too(tmp_path, monkeypatch, capsys):
    import generators.generate_report_for_commander_money as report_module

    monkeypatch.setattr(report_module, "OUTPUT_DIR", str(tmp_path))
    monkeypatch.setattr(report_module, "finish_report", lambda *a, **kw: None)
    commander = {**_person("ПЕРШИЙ Перший Першович", "Задув.", 100, 100), "ПОСАДА": constants.HIGHER_COMMANDER_TITLE}

    report_module.process_generate_report_for_commander_money([commander], [], [*LABELS, DEC_1, DEC_2])

    assert "ПЕРШИЙ Перший Першович: «Задув.» у минулому місяці (30.11.2026)" in capsys.readouterr().out
