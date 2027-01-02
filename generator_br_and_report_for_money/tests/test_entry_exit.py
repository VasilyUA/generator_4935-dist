"""БР "вхід вихід" (переміщення особового складу на позиції 100/70/170 і з них),
витяг з ЖБД до нього, завдання з БЧС, родовий відмінок ПІБ і список "Завжди
в БР" книги налаштувань. Запис колонки завдань в ОБЛІК.xlsx - tests/test_oblik_columns.py.
Усі ПІБ і назви - вигадані."""
import os
import re
import sys
from datetime import datetime
from pathlib import Path

import pytest
from docx import Document
from openpyxl import Workbook

sys.path.append(str(Path(__file__).resolve().parent.parent))

from content import br_general_catalog as catalog_module
from content import money_report_helpers as money_helpers
from content.bchs_tasks import collect_tasks, read_tasks_from_files
from content import br_flags as flags_module
from content.br_flags import always_in_br
from content.entry_exit import (
    ENTRY, EXIT, MOVE, fill, header_recipients, movement_texts, order_movements, plan_movements, validate_texts,
)
from content.name_declension import dative_person, dative_rank, genitive_person, genitive_pib, genitive_rank
from checker_accounting.report_checker import _LOG_WAR_EXTRACT_DATE_RE
from sync.constants_sync import ENTRY_EXIT_FILENAME_RE, sync_document_numbers_from_folder
from utils import project_settings as ps
from utils import settings_book as sb
import formatting.docx_utils as docx_utils_module
import generators.generate_documents_br_entry_exit as br_module
import generators.generate_extract_log_war_entry_exit as log_module

TEXTS = ps.build_entry_exit_texts({})
PLACES = ps.build_entry_exit_places({})
STATUSES = ps.build_entry_exit_statuses({})
DAYS = [datetime(2026, 11, day) for day in range(1, 31)]
PERSON = "ПЕТРЕНКО Іван Іванович"
SEQUENCE = ["Підрозділ 2", "Підрозділ 1"]


def _row(values, pib=PERSON, subdivision="Підрозділ 1", rank="солдат", position="Стрілець", **extra):
    row = {"ПІДРОЗДІЛ": subdivision, "ПОСАДА": position, "ЗВАННЯ": rank, "ПІБ": pib, **extra}
    row.update(zip(DAYS, values))
    return row


def _plan(rows, days=2, signer=None):
    return plan_movements(rows, DAYS[:days], STATUSES, signer)


def _only(by_date):
    movements = [movement for items in by_date.values() for movement in items]
    assert len(movements) == 1, movements
    return movements[0]


# ---------------------------------------------------------------- відбір


@pytest.mark.parametrize("values, kind, source, target", [
    ([30, 100], ENTRY, "інший статус", "100"),
    ([30.0, 170.0], ENTRY, "інший статус", "170"),
    (["ВП", 70], ENTRY, "інший статус", "70"),
    ([100, 170], MOVE, "100", "170"),
    ([170, 70], MOVE, "170", "70"),
    ([100, "ВП"], EXIT, "100", ""),
    ([70, "влк."], EXIT, "70", ""),
])
def test_movement_is_found_for_day_pair(values, kind, source, target):
    by_date, unknown = _plan([_row(values)])

    movement = _only(by_date)
    assert (movement.kind, movement.from_key, movement.to_key) == (kind, source, target)
    assert (movement.date, movement.next_date) == (DAYS[0], DAYS[1])
    assert unknown == {}


@pytest.mark.parametrize("values", [
    [100, 100],            # на тій самій позиції
    ["СЗЧ", 100],          # з такого статусу людина не могла вийти на позиції
    ["задут", 100],
    ["100_БПШП", 100],     # "100_БПШП" - статус БПШП, а не 100
    [100, "100_БПШП"],     # статус без тексту виходу - неможливо передбачити
    [100, "СЗЧ"],
    [None, 100],           # порожня клітинка
    [100, ""],
    [30, "ВП"],            # жоден з днів не на позиції
])
def test_no_movement(values):
    by_date, unknown = _plan([_row(values)])

    assert by_date == {}
    assert unknown == {}


def test_status_missing_from_table_is_reported_not_issued():
    by_date, unknown = _plan([_row([100, 10])])

    assert by_date == {}
    assert {status: [day for day, _row in pairs] for status, pairs in unknown.items()} == {"10": [DAYS[1]]}


def test_last_day_of_previous_month_comes_from_the_row():
    """31.10 -> 01.11: БР від 31.10 складається в запуску за листопад - значення
    31.10 є в рядку, хоч серед днів місяця його немає (utils/excel_reader.py)."""
    october_31 = datetime(2026, 10, 31)
    row = _row([100, 100])
    row[october_31] = 30

    movement = _only(_plan([row])[0])

    assert movement.kind == ENTRY
    assert (movement.date, movement.next_date) == (october_31, DAYS[0])


def test_last_day_of_month_has_no_document():
    """30.11 -> 01.12: 01.12 ще невідомий - документа за 30.11 немає."""
    row = _row([None] * 28 + [30, 100])

    by_date, _unknown = plan_movements([row], DAYS, STATUSES)

    assert list(by_date) == [DAYS[28]]


def test_signer_is_skipped():
    rows = [
        _row([30, 100]),
        _row([30, 100], pib="ПЕРШИЙ Перший Першович", position="Командир батальйону"),
        _row([30, 100], pib="ДРУГИЙ Другий Другович"),
    ]

    by_date, _unknown = _plan(rows, signer="Командир батальйону")

    assert [movement.row["ПІБ"] for movement in by_date[DAYS[0]]] == [PERSON, "ДРУГИЙ Другий Другович"]


def test_paragraph_order_follows_subdivisions_then_entries_before_exits():
    rows = [
        _row([30, 100], pib="ПЕРШИЙ Перший Першович", subdivision="Підрозділ 1"),
        _row([100, "ВП"], pib="ДРУГИЙ Другий Другович", subdivision="Підрозділ 2"),
        _row([30, 170], pib="ТРЕТІЙ Третій Третьович", subdivision="Підрозділ 2"),
    ]
    by_date, _unknown = _plan(rows)

    ordered = order_movements(by_date[DAYS[0]], SEQUENCE)

    assert [movement.row["ПІБ"].split()[0] for movement in ordered] == ["ТРЕТІЙ", "ДРУГИЙ", "ПЕРШИЙ"]


# ---------------------------------------------------------------- тексти


def test_entry_paragraph_has_deadline_person_places_and_task():
    by_date, _unknown = _plan([_row([30, 100], rank="старший сержант")])

    texts = movement_texts(_only(by_date), TEXTS, PLACES, SEQUENCE, lambda pib, day: " Здійснювати  оборону позиції. ")

    assert texts["br"].startswith("Командиру Підрозділ 1 до 09.00 02.11.2026 організувати переміщення")
    assert ("здійснити переміщення старшого сержанта ПЕТРЕНКА Івана Івановича з району зосередження в "
            "батальйонний район оборони із завданням здійснювати оборону позиції, до окремого розпорядження.") in texts["br"]
    assert texts["log"] == ("Підрозділ 1 – старшого сержанта ПЕТРЕНКА Івана Івановича з району зосередження в "
                            "батальйонний район оборони із завданням здійснювати оборону позиції;")
    assert texts["task_missing"] is False


def test_exit_paragraph_uses_status_text_and_exit_time():
    by_date, _unknown = _plan([_row([170, "ВЛК"])])

    texts = movement_texts(_only(by_date), TEXTS, PLACES, SEQUENCE, lambda pib, day: pytest.fail("БЧС не читається"))

    assert "до 24.00 02.11.2026" in texts["br"]
    assert ("солдата ПЕТРЕНКА Івана Івановича з ВОП (ТМП) в район зосередження та вибути на проходження "
            "військово-лікарської комісії, до окремого розпорядження.") in texts["br"]
    assert "в район зосередження для проходження військово-лікарської комісії;" in texts["log"]


def test_task_starting_with_abbreviation_keeps_its_case():
    by_date, _unknown = _plan([_row([30, 70])])

    texts = movement_texts(_only(by_date), TEXTS, PLACES, SEQUENCE, lambda pib, day: "КСП - чергування;")

    assert "із завданням КСП - чергування, до окремого розпорядження." in texts["br"]


def test_missing_task_is_a_gap_to_fill_in():
    by_date, _unknown = _plan([_row([30, 70])])

    texts = movement_texts(_only(by_date), TEXTS, PLACES, SEQUENCE, lambda pib, day: None)

    assert "на РОП для здійснення чергування на КСП із завданням ___," in texts["br"]
    assert texts["task_missing"] is True


def test_fill_replaces_only_known_placeholders():
    assert fill("№{number} {невідоме} {date}", {"number": "15", "date": "01.11.2026"}) == "№15 {невідоме} 01.11.2026"


def test_unknown_placeholder_or_empty_text_stops_with_explanation(capsys):
    texts = dict(TEXTS, EE_TITLE="БР {номер}", EE_POINT_5_TEXT="")

    with pytest.raises(sb.SettingsStop) as error:
        validate_texts(texts, PLACES)

    assert "{номер}" in str(error.value)
    assert "Час готовності - текст" in str(error.value)


def test_battalion_task_point_may_be_empty():
    """Пункту "Бойове завдання батальйону" в БР немає (рішення користувача) - порожні
    заголовок і текст не помилка; решта текстів порожніми бути не можуть."""
    assert (TEXTS["EE_POINT_3_HEADING"], TEXTS["EE_POINT_3_TEXT"]) == ("", "")
    assert TEXTS["EE_POINT_4_HEADING"].startswith("3.") and TEXTS["EE_POINT_5_HEADING"].startswith("4.")
    validate_texts(TEXTS, PLACES)  # не зупиняє
    assert ps.build_entry_exit_texts({"entry_exit_texts": {"EE_POINT_3_HEADING": "", "EE_POINT_5_TEXT": ""}})[
        "EE_POINT_5_TEXT"] == ps.DEFAULT_ENTRY_EXIT_TEXTS["EE_POINT_5_TEXT"]


@pytest.mark.parametrize("rank, expected", [
    ("солдат", "солдата"),
    ("старший солдат", "старшого солдата"),
    ("старший сержант", "старшого сержанта"),
    ("штаб-сержант", "штаб-сержанта"),
    ("молодший лейтенант", "молодшого лейтенанта"),
    ("капітан медичної служби", "капітана медичної служби"),
    ("старшина", "старшини"),
    ("матрос", "матроса"),
])
def test_rank_in_genitive(rank, expected):
    assert genitive_rank(rank) == expected


@pytest.mark.parametrize("rank, expected", [
    ("солдат", "солдату"),
    ("старший сержант", "старшому сержанту"),
    ("штаб-сержант", "штаб-сержанту"),
    ("капітан медичної служби", "капітану медичної служби"),
    ("старшина", "старшині"),
])
def test_rank_in_dative(rank, expected):
    assert dative_rank(rank) == expected


@pytest.mark.parametrize("rank, pib, expected", [
    ("капітан", "ПЕТРЕНКО Іван Іванович", "капітану ПЕТРЕНКУ Івану Івановичу"),
    ("майор", "КОВАЛЬСЬКИЙ Сергій Петрович", "майору КОВАЛЬСЬКОМУ Сергію Петровичу"),
    ("солдат", "ПАСІЧНИК Ілля Олегович", "солдату ПАСІЧНИКУ Іллі Олеговичу"),
    ("солдат", "СИРОТА Микола Степанович", "солдату СИРОТІ Миколі Степановичу"),
    ("солдат", "ПЕТРЕНКО Олена Петрівна", "солдату ПЕТРЕНКО Олені Петрівні"),
    ("солдат", "КОВАЛЬСЬКА Ольга Іванівна", "солдату КОВАЛЬСЬКІЙ Ользі Іванівні"),
    ("солдат", "ПЕТРОВА Любов Іванівна", "солдату ПЕТРОВІЙ Любові Іванівні"),
])
def test_person_in_dative(rank, pib, expected):
    assert dative_person(rank, pib) == (expected, [])


@pytest.mark.parametrize("pib, expected", [
    ("ПЕТРЕНКО Іван Іванович", "ПЕТРЕНКА Івана Івановича"),
    ("ПЕТРЕНКО Олена Петрівна", "ПЕТРЕНКО Олени Петрівни"),
    ("КОВАЛЬСЬКА Марія Петрівна", "КОВАЛЬСЬКОЇ Марії Петрівни"),
    ("ПАСІЧНИК Ілля Олегович", "ПАСІЧНИКА Іллі Олеговича"),
    ("СИРОТА Микола Степанович", "СИРОТИ Миколи Степановича"),
    ("ПЕТРОВА Любов Іванівна", "ПЕТРОВОЇ Любові Іванівни"),
])
def test_pib_in_genitive(pib, expected):
    assert genitive_pib(pib) == (expected, [])


@pytest.mark.parametrize("pib, expected", [
    ("ЛЕСІВ Іван Іванович", "ЛЕСІВА Івана Івановича"),    # словник дає "Лесева"
    ("МАРКО Іван Іванович", "МАРКА Івана Івановича"),    # словник вважає незмінним
])
def test_dictionary_is_not_trusted_for_masculine_surnames_it_gets_wrong(pib, expected):
    assert genitive_pib(pib) == (expected, [pib.split()[0]])


def test_indeclinable_surnames_stay_as_they_are():
    assert genitive_pib("ЛІ Іван Іванович") == ("ЛІ Івана Івановича", [])
    assert genitive_pib("МАРКО Олена Петрівна") == ("МАРКО Олени Петрівни", [])


def test_word_missing_from_dictionary_is_declined_by_rules_and_reported():
    person, doubtful = genitive_person("солдат", "П'ЯТИЙ П'ятий П'ятович")

    assert person == "солдата П'ЯТОГО П'ятого П'ятовича"
    assert doubtful == ["П'ятий"]


def test_text_edited_in_the_book_goes_into_the_paragraph(tmp_path):
    """Незмінний текст - лише з книги: змінений там абзац потрапляє в документ."""
    path = tmp_path / sb.SETTINGS_FILE_NAME
    ps.write_settings(str(path), _sample_settings())
    workbook = sb.load_editable(str(path))
    sheet = workbook[ps.ENTRY_EXIT_BOOK_SHEET]
    cell = next(row[1] for row in sheet.iter_rows() if row[3].value == "EE_EXIT_PARAGRAPH")
    cell.value = "Власний текст: {person} {from} {status_text} до {deadline}."
    sb.save_workbook(workbook, str(path))

    texts = ps.build_entry_exit_texts(ps.read_settings(str(path)))
    by_date, _unknown = _plan([_row([100, "ВП"])])

    assert movement_texts(_only(by_date), texts, PLACES, SEQUENCE, None)["br"] == (
        "Власний текст: солдата ПЕТРЕНКА Івана Івановича з батальйонного району оборони в район зосередження та "
        "вибути в щорічну основну відпустку згідно з графіком відпусток до 24.00 02.11.2026."
    )


def _sample_settings():
    import importlib.util

    spec = importlib.util.spec_from_file_location(
        "entry_exit_generate_sample", Path(__file__).resolve().parent.parent / "resources_example" / "generate_sample.py")
    sample = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(sample)
    return sample.settings_example(datetime(2026, 11, 27))


# ---------------------------------------------------------------- книга налаштувань


def test_book_without_entry_exit_parts_gets_them_in_place_silently(tmp_path, capsys):
    """Книга, створена до БР "вхід вихід": аркуш "Вхід і вихід" і колонка
    "Вхід/вихід бат №" дописуються на місці, мовчки, без копії; решта - та сама."""
    path = tmp_path / sb.SETTINGS_FILE_NAME
    ps.write_settings(str(path), _sample_settings())
    workbook = sb.load_editable(str(path))
    del workbook[ps.ENTRY_EXIT_BOOK_SHEET]
    numbers = workbook[ps.NUMBERS_SHEET]
    numbers.delete_cols(numbers.max_column)
    sb.save_workbook(workbook, str(path))
    before = ps.read_settings(str(path))
    assert before["entry_exit_texts"] is None
    number_column = ps.NUMBER_TABLES[ps.ENTRY_EXIT][0][1].key
    with sb.open_for_reading(str(path)) as book:
        assert number_column not in sb.table_column_keys(book, ps.NUMBERS_SHEET, ps.NUMBER_COLUMNS)

    settings = ps.load_settings(str(path), None, str(tmp_path))

    assert capsys.readouterr().out == ""
    assert os.listdir(tmp_path) == [sb.SETTINGS_FILE_NAME]
    assert ps._layout_view(settings) == ps._layout_view(before)
    assert settings["entry_exit_texts"] == ps.DEFAULT_ENTRY_EXIT_TEXTS
    with sb.open_for_reading(str(path)) as book:
        assert sb.has_table(book, ps.ENTRY_EXIT_BOOK_SHEET, ps.ENTRY_EXIT_STATUSES_SHEET)
        assert number_column in sb.table_column_keys(book, ps.NUMBERS_SHEET, ps.NUMBER_COLUMNS)
    written = path.read_bytes()

    ps.load_settings(str(path), None, str(tmp_path))  # уже все є - книга більше не змінюється

    assert path.read_bytes() == written


def test_number_column_is_read_into_entry_exit_numbers(tmp_path):
    path = tmp_path / sb.SETTINGS_FILE_NAME
    ps.write_settings(str(path), _sample_settings())

    numbers = ps.build_entry_exit_number_dict(ps.read_settings(str(path))["numbers"], 11, 2026)

    assert numbers["02.11.2026"] == {"бат": "107"}
    assert numbers["03.11.2026"] == {"бат": ""}


# ---------------------------------------------------------------- БЧС


def _bchs_file(path, people):
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "БЧС"
    sheet.append([None, None, "ПО ДОКУМЕНТАХ НА ВИПЛАТИ"])
    sheet.append(["№", "Прізвище, ім'я та по батькові", "Бойове завдання яке виконує військовослужбовець"])
    for number, (pib, task) in enumerate(people, start=1):
        sheet.append([number, pib, task])
    os.makedirs(os.path.dirname(path), exist_ok=True)
    workbook.save(path)


def test_bchs_reader_falls_back_to_openpyxl(tmp_path, monkeypatch):
    from content import bchs_tasks

    path = tmp_path / "Підрозділ 1.xlsx"
    _bchs_file(path, [("ПЕТРЕНКО Іван Іванович", "оборона  ВОП"), ("ДРУГИЙ Другий Другович", 17)])
    fast = read_tasks_from_files([str(path)])

    def broken(_path):
        raise ValueError("нестандартний файл")

    monkeypatch.setattr(bchs_tasks, "XlsxBook", broken)

    assert fast == read_tasks_from_files([str(path)]) == {"ПЕТРЕНКО ІВАН ІВАНОВИЧ": "оборона ВОП",
                                                         "ДРУГИЙ ДРУГИЙ ДРУГОВИЧ": "17"}


def test_bchs_task_of_the_latest_day_then_file_outside_signal(tmp_path):
    root = tmp_path / "information_unit"
    _bchs_file(root / "02.11.2026" / "Підрозділ 1.xlsx", [("ПЕТРЕНКО Іван Іванович", "оборона ВОП"),
                                                          ("П’ЯТИЙ П’ятий П’ятович", "чергування на РОП")])
    _bchs_file(root / "04.11.2026" / "Підрозділ 1.xlsx", [("П’ЯТИЙ П’ятий П’ятович", None),
                                                          ("ПЕТРЕНКО Іван Іванович", "резерв")])
    _bchs_file(root / "05.11.2026" / "Підрозділ 1.xlsx", [("ПЕТРЕНКО Іван Іванович", "не цей день")])
    _bchs_file(root / "Управління.xlsx", [("ПЕРШИЙ Перший Першович", "управління підрозділами"),
                                         ("ПЕТРЕНКО Іван Іванович", "не з цього файлу")])
    _bchs_file(root / "Інше.xlsx", [("ДРУГИЙ Другий Другович", "не з цього файлу")])

    tasks = collect_tasks(str(root), [datetime(2026, 11, 2), datetime(2026, 11, 4), datetime(2026, 11, 3)],
                          "управління.xlsx")

    assert tasks == {
        "ПЕТРЕНКО ІВАН ІВАНОВИЧ": "резерв",  # найпізніший із завантажених днів
        "ПЯТИЙ ПЯТИЙ ПЯТОВИЧ": "",  # 04.11 у БЧС є, але завдання порожнє - порожньо (рішення користувача)
        "ПЕРШИЙ ПЕРШИЙ ПЕРШОВИЧ": "управління підрозділами",  # файл поза Signal
    }


def test_bchs_file_without_task_column_gives_nothing(tmp_path):
    path = tmp_path / "Підрозділ 1.xlsx"
    workbook = Workbook()
    workbook.active.title = "БЧС"
    workbook.active.append(["№", "Прізвище, ім'я та по батькові", "Посада"])
    workbook.active.append([1, "ПЕТРЕНКО Іван Іванович", "Стрілець"])
    workbook.save(path)

    assert read_tasks_from_files([str(path)]) == {}


# ---------------------------------------------------------------- кому ставиться завдання

RULES = {
    "штаб": {"addressee": "Начальнику штабу", "direct": False, "from_bchs": False},
    "управління": {"addressee": "", "direct": True, "from_bchs": False},
}
CHIEF = "Начальник штабу - заступник командира батальйону"


def _texts_of(values, task="оборона позиції", **row):
    by_date, _unknown = _plan([_row(values, **row)])
    return movement_texts(_only(by_date), TEXTS, PLACES, SEQUENCE, lambda person_row, day: task, RULES, CHIEF)


def test_staff_subdivision_is_addressed_to_the_chief_of_staff():
    texts = _texts_of([30, 100], subdivision="ШТАБ")

    assert texts["br"].startswith("Начальнику штабу до 09.00 02.11.2026 організувати переміщення особового складу")
    assert "здійснити переміщення солдата ПЕТРЕНКА Івана Івановича з району зосередження" in texts["br"]


def test_direct_task_is_addressed_to_the_person_in_dative():
    entry = _texts_of([30, 100], subdivision="Управління", rank="капітан")
    exit_ = _texts_of([100, "ВП"], subdivision="Управління", rank="капітан")

    assert entry["br"] == ("Капітану ПЕТРЕНКУ Івану Івановичу до 09.00 02.11.2026 переміститися з району "
                           "зосередження в батальйонний район оборони із завданням оборона позиції, до окремого "
                           "розпорядження.")
    assert exit_["br"] == ("Капітану ПЕТРЕНКУ Івану Івановичу до 24.00 02.11.2026 переміститися з батальйонного "
                           "району оборони в район зосередження та вибути в щорічну основну відпустку згідно з графіком "
                           "відпусток, до окремого розпорядження.")
    assert entry["log"].startswith("Управління – капітана ПЕТРЕНКА Івана Івановича з району зосередження")


def test_chief_of_staff_himself_gets_the_task_directly():
    texts = _texts_of([30, 170], position=CHIEF, rank="майор")

    assert texts["br"].startswith("Майору ПЕТРЕНКУ Івану Івановичу до 09.00 02.11.2026 переміститися з району "
                                  "зосередження на ВОП")


def test_own_subdivision_status_enters_from_its_assembly_area_and_return_ends_command():
    entry = _texts_of(["ВСПД", 100])
    exit_ = _texts_of([100, "ВСПД"])
    by_date, unknown = _plan([_row([100, "ПОВЕР", 100])], days=3)

    assert "з району зосередження свого підрозділу в батальйонний район оборони" in entry["br"]
    assert "з батальйонного району оборони в район зосередження свого підрозділу, до окремого" in exit_["br"]
    [movement] = [movement for items in by_date.values() for movement in items]  # повернення з ПОВЕР не буває
    assert movement.kind == EXIT and "повернутися в підпорядкування своєму підрозділу" in movement.status["br_text"]
    assert unknown == {}


@pytest.mark.parametrize("task, expected", [
    ("Охорона КСП згідно наказу від 03.10.2025 до окремого розпорядження.", "охорона КСП згідно наказу від 03.10.2025"),
    ("чергування, до окремого розпорядження;", "чергування"),
    ("Здійснювати оборону ВОП", "здійснювати оборону ВОП"),
])
def test_task_ends_with_until_further_order_only_once(task, expected):
    texts = _texts_of([30, 100], task=task)

    assert texts["br"].endswith(f"із завданням {expected}, до окремого розпорядження.")
    assert texts["br"].count("до окремого розпорядження") == 1


def test_br_task_comes_from_bchs_of_the_entry_day_or_from_oblik_without_bchs(monkeypatch, tmp_path):
    root = tmp_path / "information_unit"
    _bchs_file(root / "02.11.2026" / "Підрозділ 1.xlsx", [(PERSON, "оборона ВОП"), ("ДРУГИЙ Другий Другович", None)])
    _bchs_file(root / "05.11.2026" / "Підрозділ 1.xlsx", [(PERSON, "резерв")])
    monkeypatch.setattr(br_module, "INFORMATION_UNIT_DIR", str(root))
    monkeypatch.setattr(br_module, "BCHS_KEEP_FILE_NAME", "")
    monkeypatch.setattr(br_module, "ENTRY_EXIT_RECIPIENTS", RULES)
    monkeypatch.setattr(br_module, "COMMANDER_TITLE", CHIEF)
    task_header = "Завдання яке виконує військовослужбовець подають в БЧС"
    task_for = br_module.default_task_for()

    assert task_for(_row([]), datetime(2026, 11, 2)) == "оборона ВОП"
    assert task_for(_row([]), datetime(2026, 11, 4)) == "резерв"  # 04.11 немає - найближчий день
    assert task_for(_row([], pib="ДРУГИЙ Другий Другович"), datetime(2026, 11, 2)) == ""  # у БЧС порожньо
    assert task_for(_row([], pib="ТРЕТІЙ Третій Третьович"), datetime(2026, 11, 2)) is None
    assert task_for(_row([], subdivision="Штаб", **{task_header: "за посадою"}), datetime(2026, 11, 2)) == "за посадою"
    assert task_for(_row([], position=CHIEF, **{task_header: "штаб"}), datetime(2026, 11, 2)) == "штаб"


HIGHER = ["ЗКБ", "ЗКБзО", "ЗКБзТ", "НШ-ЗКБ", "ГС", "НГБС"]


def test_header_lists_only_those_who_get_tasks():
    rows = [
        _row([30, 100], subdivision="Підрозділ 1"),
        _row([30, 100], pib="ДРУГИЙ Другий Другович", subdivision="Підрозділ 3"),  # немає в таблиці "Підрозділи"
        _row([30, 100], pib="ТРЕТІЙ Третій Третьович", subdivision="ШТАБ"),
        _row([30, 100], pib="ЧЕТВЕРТИЙ Четвертий Четвертович", subdivision="Управління",
             position="Заступник командира батальйону з озброєння"),
        _row([30, 100], pib="ПЯТИЙ Пятий Пятович", subdivision="Управління", position="Водій"),
        _row([30, 100], pib="ШОСТИЙ Шостий Шостович", subdivision="Підрозділ 1"),
    ]
    by_date, _unknown = _plan(rows)

    higher, subdivisions = header_recipients(by_date[DAYS[0]], RULES, CHIEF, HIGHER, SEQUENCE)

    # "Начальнику штабу" - НШ-ЗКБ; ЗКБ з озброєння напряму - ЗКБзО; водієві скорочення немає.
    assert higher == ["ЗКБзО", "НШ-ЗКБ"]
    # Порядок - як у таблиці "Підрозділи" (SEQUENCE: Підрозділ 2, Підрозділ 1), решта - після них.
    assert subdivisions == ["Підрозділ 1", "Підрозділ 3"]


def test_header_of_the_document_and_points_without_battalion_task(monkeypatch, tmp_path):
    folders = _install(monkeypatch, tmp_path, {"01.11.2026": {"бат": "15"}})
    monkeypatch.setattr(br_module, "SEQUENCE_HIGHER_COMMANDER", HIGHER)
    monkeypatch.setattr(br_module, "ENTRY_EXIT_RECIPIENTS", RULES)
    rows = [
        _row([30, 100], subdivision="Підрозділ 2"),
        _row([100, 100], pib="ПЕРШИЙ Перший Першович", position="Командир батальйону", rank="підполковник"),
        _row([100, 100], pib="ДРУГИЙ Другий Другович", position="Начальник штабу", rank="майор"),
    ]

    br_module.generate_entry_exit_documents(rows, DAYS[:2], [], "НАЗВА", "", lambda row, day: "оборона")

    for document in (folders["br"] / "№15 вхід вихід 01.11.2026.docx",
                     folders["extractbr"] / "Витяг №15 вхід вихід 01.11.2026.docx"):
        lines = [paragraph.text.strip() for paragraph in Document(str(document)).paragraphs if paragraph.text.strip()]
        assert "КОМАНДИРУ Підрозділ 2" in lines
        assert not any(line.startswith(("ЗКБ", "НШ")) for line in lines)  # нікому з них завдань немає
        assert "3. БОЙОВЕ ЗАВДАННЯ ПІДРОЗДІЛАМ." in lines and "4. ЧАС ГОТОВНОСТІ ДО ДІЙ" in lines
        assert not any("БОЙОВЕ ЗАВДАННЯ БАТАЛЬЙОНУ" in line for line in lines)


def test_acquaintance_people_follow_the_header():
    from formatting.acquaintance_sheet import acquaintance_people, missing_recipients

    people = [
        {"short": "Підрозділ 1", "position": "Командир підрозділу 1", "rank": "капітан", "pib": "ПЕРШИЙ Перший"},
        {"short": "ЗКБзО", "position": "Заступник командира батальйону з озброєння", "rank": "майор", "pib": "ДРУГИЙ Другий"},
        {"short": "підрозділ 2", "position": "Командир підрозділу 2", "rank": "лейтенант", "pib": "ТРЕТІЙ Третій"},
    ]

    chosen = acquaintance_people(["ЗКБзО", "НШ-ЗКБ", "Підрозділ 2", "Підрозділ 1"], people)

    assert [person["pib"] for person in chosen] == ["ДРУГИЙ Другий", "ТРЕТІЙ Третій", "ПЕРШИЙ Перший"]
    assert missing_recipients(["ЗКБзО", "НШ-ЗКБ", "Підрозділ 2"], people) == ["НШ-ЗКБ"]


def test_br_ends_with_acquaintance_sheet_and_extract_has_none(monkeypatch, tmp_path):
    import formatting.acquaintance_sheet as sheet_module

    folders = _install(monkeypatch, tmp_path, {"01.11.2026": {"бат": "15"}})
    monkeypatch.setattr(br_module, "SEQUENCE_HIGHER_COMMANDER", HIGHER)
    monkeypatch.setattr(br_module, "ENTRY_EXIT_RECIPIENTS", RULES)
    monkeypatch.setattr(sheet_module, "SHORT_UNIT_BATTALION", "0 бат")
    monkeypatch.setattr(sheet_module, "SHORT_UNIT_BRIGADE", "00 обрбр")
    import constants

    monkeypatch.setattr(constants, "ACQUAINTANCE_PEOPLE", [
        {"short": "Підрозділ 2", "position": "Командир підрозділу 2", "rank": "капітан", "pib": "ЧЕТВЕРТИЙ Четвертий"},
        {"short": "Підрозділ 1", "position": "Командир підрозділу 1", "rank": "майор", "pib": "П'ЯТИЙ П'ятий"},
    ])
    monkeypatch.setattr(sheet_module, "LANTERN_TEXTS", dict(ps.DEFAULT_LANTERN_TEXTS, LANTERN_PERSON="лейтенант Шостий ШОСТИЙ"))
    monkeypatch.setattr(sheet_module, "ACQUAINTANCE_TEXTS", dict(ps.DEFAULT_ACQUAINTANCE_TEXTS))
    rows = [
        _row([30, 100], subdivision="Підрозділ 2"),
        _row([100, 100], pib="ПЕРШИЙ Перший Першович", position="Командир батальйону", rank="підполковник"),
        _row([100, 100], pib="ДРУГИЙ Другий Другович", position="Начальник штабу", rank="майор"),
    ]

    br_module.generate_entry_exit_documents(rows, DAYS[:2], [], "НАЗВА", "", lambda row, day: "оборона")

    br = Document(str(folders["br"] / "№15 вхід вихід 01.11.2026.docx"))
    lines = [paragraph.text.strip() for paragraph in br.paragraphs if paragraph.text.strip()]
    assert "АРКУШ ДОВЕДЕННЯ" in lines and "бойового розпорядження командира 0 бат 00 обрбр" in lines
    table = br.tables[-1]
    assert [cell.text for cell in table.rows[0].cells] == ["Посада", "Військове звання", "Підпис", "П.І.Б",
                                                           "Дата ознайомлення"]
    # У шапці цього БР лише Підрозділ 2 - лише його командир, далі 5 порожніх рядків.
    assert [cell.text for cell in table.rows[1].cells] == ["Командир підрозділу 2", "капітан", "", "ЧЕТВЕРТИЙ Четвертий", "01.11.2026"]
    assert len(table.rows) == 1 + 1 + 5
    assert lines[-9:] == ["Надруковано в двох примірниках", "Прим. № 1: 0 бат", "Прим. № 2: 00 обрбр, у справу",
                          "Пункт 1.2 ПСІ ЗСУ-2025", "Виконано та надруковано гриф обмеження доступу надав:",
                          "Начальник групи планування, заступник начальника штабу 0 бат 00 обрбр",
                          "лейтенант Шостий ШОСТИЙ", "Виконано на АРМ № ___", "01.11.2026"]
    extract = Document(str(folders["extractbr"] / "Витяг №15 вхід вихід 01.11.2026.docx"))
    assert not any("АРКУШ ДОВЕДЕННЯ" in paragraph.text for paragraph in extract.paragraphs)
    assert not extract.tables


def test_recipient_subdivision_can_be_listed_once():
    settings = {"entry_exit_recipients": [
        {"subdivisions": ["Штаб"], "addressee": "Начальнику штабу", "direct": False, "from_bchs": False, "_row": 5},
        {"subdivisions": ["ШТАБ "], "addressee": "", "direct": True, "from_bchs": True, "_row": 6},
    ]}

    with pytest.raises(sb.SettingsError, match="уже є в рядку 5"):
        ps.build_entry_exit_recipients(settings)


def test_former_paragraph_start_becomes_addressee_and_new_texts_get_defaults():
    texts = ps.build_entry_exit_texts({"entry_exit_texts": {
        "EE_ENTRY_PARAGRAPH": "Командиру {subdivision} до {deadline} - свій текст {task}.",
    }})

    assert texts["EE_ENTRY_PARAGRAPH"] == "{addressee} до {deadline} - свій текст {task}."
    assert texts["EE_DIRECT_ENTRY_PARAGRAPH"] == ps.DEFAULT_ENTRY_EXIT_TEXTS["EE_DIRECT_ENTRY_PARAGRAPH"]


# ---------------------------------------------------------------- номери з папки


@pytest.mark.parametrize("name, expected", [
    ("№15 вхід вихід 05.03.2026.docx", ("15", "05.03.2026")),
    ("Витяг №15 вхід вихід 05.03.2026.pdf", ("15", "05.03.2026")),
    ("№7 Вхід Вихід 01.11.2026.docx", ("7", "01.11.2026")),
    ("Витяг з ЖБД для БР - №15 05.03.2026 вхід вихід.docx", None),
    ("№117 ЩОДЕННА 13.07.2026.docx", None),
])
def test_entry_exit_file_name(name, expected):
    match = ENTRY_EXIT_FILENAME_RE.search(name)
    assert (match.groups() if match else None) == expected


def test_folder_sync_reads_entry_exit_numbers_only_when_asked(tmp_path):
    for name in ("№15 вхід вихід 02.11.2026.docx", "№101 ЩОДЕННА 01.11.2026.docx"):
        (tmp_path / name).write_bytes(b"")
    day = {"01.11.2026": {"бат": "", "брг": ""}}

    entry_exit = {"01.11.2026": {"бат": "9"}, "02.11.2026": {"бат": ""}}
    sync_document_numbers_from_folder(str(tmp_path), "", day, list(day), {}, [], {}, [], persist=False,
                                      number_of_documents_brs_entry_exit=entry_exit,
                                      original_entry_exit_keys=list(entry_exit))
    assert entry_exit == {"01.11.2026": {"бат": ""}, "02.11.2026": {"бат": "15"}}
    assert day["01.11.2026"]["бат"] == "101"

    # Без відповіді "Так" на БР "вхід вихід" ці файли не зчитуються (і нічого не ламають).
    day = {"01.11.2026": {"бат": "", "брг": ""}}
    sync_document_numbers_from_folder(str(tmp_path), "", day, list(day), {}, [], {}, [], persist=False)
    assert day["01.11.2026"]["бат"] == "101"


@pytest.mark.parametrize("name", [
    "Витяг з ЖБД для БР - №15 05.03.2026 вхід вихід.docx",
    "Витяг з ЖБД для БР - №15 05.03.2026 вхід вихід.docx",  # колишня назва
    "Витяг з ЖБД для БР - №15 05.03.2026 ЗАВДАННЯ.docx",
    "Витяг з ЖБД для БР - №15 05.03.2026 ЩОТИЖНЕВА.docx",  # колишня назва
])
def test_log_war_checker_sees_entry_exit_and_task_extracts(name):
    match = _LOG_WAR_EXTRACT_DATE_RE.search(name)
    assert match and match.group(1) == "05.03.2026"


# ---------------------------------------------------------------- документи


def _values(number="15", date="01.11.2026"):
    return {"unit": "0 бат 00 обрбр", "battalion": "0 бат", "battalion_full": "0 батальйону", "brigade": "00 обрбр",
            "number": number, "date": date, "previous_date": "31.10.2026", "brigade_number": "1001",
            "city": "НАЗВА", "coordinates": "36T TT 12345 67890"}


def test_log_text_with_todays_order_only():
    text = log_module.entry_exit_log_text(TEXTS, today={"values": _values(), "paragraphs": ["Абзац БР."]})

    assert "4. Коротке викладення" in text and "№1001 від 31.10.2026" in text
    assert "На виконання бойового розпорядження командира 0 бат 00 обрбр №15 від 01.11.2026, здійснити:\nАбзац БР." in text
    assert "6. Відомості про виконання" in text
    assert "здійснено переміщення" not in text


def test_log_text_with_yesterdays_order_only():
    previous = {"values": dict(_values(), date="02.11.2026", order_number="15", order_date="01.11.2026"),
                "lines": ["Підрозділ 1 – солдата ПЕТРЕНКА Івана Івановича ...;"]}

    text = log_module.entry_exit_log_text(TEXTS, previous=previous)

    assert "4. Коротке" not in text and "5. Рішення" not in text
    assert ("02.11.2026 відповідно до бойового розпорядження командира 0 бат 00 обрбр №15 від 01.11.2026 здійснено "
            "переміщення особового складу:\nПідрозділ 1 – солдата ПЕТРЕНКА Івана Івановича ...;") in text


def _install(monkeypatch, tmp_path, numbers, texts=TEXTS):
    folders = {name: tmp_path / name for name in ("br", "extractbr", "logwar")}
    for folder in folders.values():
        folder.mkdir()
    monkeypatch.setattr(br_module, "OUTPUT_DIR_BR", str(folders["br"]))
    monkeypatch.setattr(br_module, "OUTPUT_DIR_EXTRACT_BR", str(folders["extractbr"]))
    monkeypatch.setattr(docx_utils_module, "OUTPUT_DIR_COMBAT_LOG_EXTRACT_WAR", str(folders["logwar"]))
    monkeypatch.setattr(br_module, "NUMBER_OF_DOCUMENTS_BRS_ENTRY_EXIT", numbers)
    monkeypatch.setattr(br_module, "NUMBER_OF_DOCUMENTS_BRS_EVERY_DAY", {"01.11.2026": {"брг": "1001"}})
    monkeypatch.setattr(br_module, "ENTRY_EXIT_TEXTS", texts)
    monkeypatch.setattr(br_module, "ENTRY_EXIT_PLACES", PLACES)
    monkeypatch.setattr(br_module, "ENTRY_EXIT_STATUSES", STATUSES)
    monkeypatch.setattr(br_module, "SEQUENCE", SEQUENCE)
    monkeypatch.setattr(br_module, "HIGHER_COMMANDER_TITLE", "Командир батальйону")
    monkeypatch.setattr(br_module, "COMMANDER_TITLE", "Начальник штабу")
    monkeypatch.setattr(br_module, "SHORT_UNIT_BATTALION", "0 бат")
    monkeypatch.setattr(br_module, "SHORT_UNIT_BRIGADE", "00 обрбр")
    monkeypatch.setattr(br_module, "FULL_UNIT_BUT", "0 батальйону")
    return folders


def _text(path):
    document = Document(str(path))
    parts = [paragraph.text for paragraph in document.paragraphs]
    parts += [cell.text for table in document.tables for row in table.rows for cell in row.cells]
    return "\n".join(parts)


def test_documents_of_the_month(monkeypatch, tmp_path):
    """01.11 - вхід (БР №15), 03.11 - вихід (номера немає): БР, витяг з БР і
    витяги з ЖБД за дні БР і за наступні (пункт 6)."""
    point_5 = "Тестовий текст пункту 5 з книги."
    folders = _install(monkeypatch, tmp_path, {"01.11.2026": {"бат": "15"}, "03.11.2026": {"бат": ""}},
                       dict(TEXTS, EE_POINT_5_TEXT=point_5))
    rows = [
        _row([30, 100, 100, "ВП"], rank="старший сержант"),
        _row([30, 100, 100, 100], pib="ПЕРШИЙ Перший Першович", position="Командир батальйону", rank="підполковник"),
        _row([100, 100, 100, 100], pib="ДРУГИЙ Другий Другович", position="Начальник штабу", rank="майор"),
    ]

    count = br_module.generate_entry_exit_documents(rows, DAYS[:4], [], "НАЗВА", "36T TT 12345 67890",
                                                    lambda pib, day: "оборона позиції")

    assert count == 2
    assert sorted(os.listdir(folders["br"])) == ["вхід вихід 03.11.2026.docx", "№15 вхід вихід 01.11.2026.docx"]
    assert sorted(os.listdir(folders["extractbr"])) == ["Витяг вхід вихід 03.11.2026.docx", "Витяг №15 вхід вихід 01.11.2026.docx"]
    assert sorted(os.listdir(folders["logwar"])) == [
        "Витяг з ЖБД для БР - 03.11.2026 вхід вихід.docx",
        "Витяг з ЖБД для БР - 04.11.2026 вхід вихід.docx",
        "Витяг з ЖБД для БР - №15 01.11.2026 вхід вихід.docx",
        "Витяг з ЖБД для БР - №15 02.11.2026 вхід вихід.docx",
    ]
    br = _text(folders["br"] / "№15 вхід вихід 01.11.2026.docx")
    assert "БОЙОВЕ РОЗПОРЯДЖЕННЯ КОМАНДИРА 0 бат 00 обрбр №15 КСП НАЗВА (36T TT 12345 67890), 06.00 01.11.2026." in br
    assert "Командиру Підрозділ 1 до 09.00 02.11.2026" in br
    assert "старшого сержанта ПЕТРЕНКА Івана Івановича з району зосередження" in br
    assert "із завданням оборона позиції" in br
    assert point_5 in br
    assert "ПЕРШОГО" not in br  # командир, який підписує, - не в абзацах
    assert "ВИТЯГ З БОЙОВОГО РОЗПОРЯДЖЕННЯ" in _text(folders["extractbr"] / "Витяг №15 вхід вихід 01.11.2026.docx")
    exit_br = _text(folders["br"] / "вхід вихід 03.11.2026.docx")
    assert "№___" in exit_br and "до 24.00 04.11.2026" in exit_br
    log_next_day = _text(folders["logwar"] / "Витяг з ЖБД для БР - №15 02.11.2026 вхід вихід.docx")
    assert "02.11.2026 відповідно до бойового розпорядження командира 0 бат 00 обрбр №15 від 01.11.2026" in log_next_day
    assert "5. Рішення" not in log_next_day


def test_nobody_moves_means_no_documents(monkeypatch, tmp_path):
    folders = _install(monkeypatch, tmp_path, {})

    count = br_module.generate_entry_exit_documents([_row([100, 100, 100])], DAYS[:3], [], "НАЗВА", "", lambda *a: None)

    assert count == 0
    assert all(os.listdir(folder) == [] for folder in folders.values())


# ---------------------------------------------------------------- "Завжди в БР"


def test_always_in_br_list_ignores_case_apostrophes_and_spaces(monkeypatch):
    monkeypatch.setattr(flags_module, "ALWAYS_IN_BR", ["п’ятий  П'ятий П'ятович"])

    assert always_in_br({"ПІБ": "П'ЯТИЙ П'ятий П'ятович"})
    assert not always_in_br({"ПІБ": PERSON})
    assert not always_in_br({"ПІБ": None})
    assert always_in_br({"ПІБ": PERSON}, names=[PERSON])


def _zaduv(value):
    return isinstance(value, str) and value.strip().upper().startswith("ЗАДУВ")


def test_report_is_not_changed_by_the_list(monkeypatch):
    monkeypatch.setattr(money_helpers, "_is_not_paid_value", _zaduv)
    monkeypatch.setattr(flags_module, "ALWAYS_IN_BR", [PERSON])
    listed = _row(["Задув"] * 30)
    plain = _row(["Задув"] * 30, pib="ДРУГИЙ Другий Другович")

    assert money_helpers._exclude_szch_whole_month([listed, plain], DAYS) == []


def test_zaduv_started_this_month_stays_in_br_only_on_the_list(monkeypatch):
    monkeypatch.setattr(money_helpers, "_is_not_paid_value", _zaduv)
    monkeypatch.setattr(flags_module, "ALWAYS_IN_BR", [PERSON])
    listed = _row([100] * 10 + ["Задув"] * 20)
    plain = _row([100] * 10 + ["Задув"] * 20, pib="ДРУГИЙ Другий Другович")

    assert money_helpers._exclude_by_szch_started_this_month([listed, plain], DAYS) == [listed]


def test_daily_br_takes_zaduv_from_the_list(monkeypatch):
    monkeypatch.setattr(catalog_module, "_is_not_paid_value", _zaduv)
    monkeypatch.setattr(catalog_module, "MONEY_REPORT_CATEGORIES", {100: {}, 30: {}, 10: {}})
    monkeypatch.setattr(catalog_module, "SECTION_LISTS", {"підрозділ1": []})
    monkeypatch.setattr(flags_module, "ALWAYS_IN_BR", ["ПЕРШИЙ Перший Першович"])
    rows = [
        _row(["Задув"], pib="ПЕРШИЙ Перший Першович"),
        _row(["Задув"], pib="ДРУГИЙ Другий Другович"),
        _row([100], pib="ТРЕТІЙ Третій Третьович"),
        _row([30], pib="ПЕРШИЙ Перший Першович"),
    ]

    sections = catalog_module.generate_content_br_general(rows, DAYS[0], {"ПОСАДА": "Командир батальйону"})

    assert [row["ПІБ"].split()[0] for row in sections["підрозділ1"]] == ["ПЕРШИЙ", "ТРЕТІЙ"]


@pytest.mark.parametrize("value, in_orders", [
    (100, True), (70, True), (170, True), ("100", True), (100.0, True),
    (30, False), (10, False), (50, False), (None, False), ("ВП", False), ("100_ВПБП", False), ("100_БПШП", False),
    ("100_ДТЛ", False), ("10_МЕД", False), ("100_ЗРАДН", False), ("РТГр_100", False),
])
def test_daily_br_takes_only_those_on_positions(monkeypatch, value, in_orders):
    """РЕГРЕСІЯ (27.12.2026): у щоденне БР і витяг з ЖБД потрапляли люди з "100_ВПБП", "100_БПШП",
    "100_ДТЛ", "10_МЕД" - кожен пункт виплат книги налаштувань, крім 30 і 10, вважався позиціями."""
    points = (30, 50, 100, 170, 70, 10, "РТГр_100", "100_ЗРАДН", "10_МЕД", "NOT_PAID", "100_ВПБП", "100_БПШП", "100_ДТЛ")
    monkeypatch.setattr(catalog_module, "MONEY_REPORT_CATEGORIES", {point: {} for point in points})
    monkeypatch.setattr(catalog_module, "SECTION_LISTS", {"підрозділ1": []})
    monkeypatch.setattr(flags_module, "ALWAYS_IN_BR", [])

    sections = catalog_module.generate_content_br_general([_row([value])], DAYS[0], {"ПОСАДА": "Командир батальйону"})

    assert bool(sections["підрозділ1"]) is in_orders


def _stays(row, value):
    return _zaduv(value) and row.get("ПІБ") == PERSON


@pytest.mark.parametrize("values, expected, expected_plain", [
    ([30, 100, "Задув", 30], [(DAYS[0], ENTRY), (DAYS[2], EXIT)], [(DAYS[0], ENTRY)]),  # Задув - ще на 100
    ([100, "Задув", 170], [(DAYS[1], MOVE)], []),  # Задув - ще на 100, далі переміщення на 170
    (["Задув", 100], [], []),  # до Задув позицій не було - як завжди
])
def test_list_person_stays_on_positions_in_non_payment_days(values, expected, expected_plain):
    def kinds(pib):
        by_date, _unknown = plan_movements([_row(values, pib=pib)], DAYS[:len(values)], STATUSES,
                                           stays_on_positions=_stays)
        return [(day, movement.kind) for day, items in sorted(by_date.items()) for movement in items]

    assert kinds(PERSON) == expected
    assert kinds("ДРУГИЙ Другий Другович") == expected_plain


def test_warnings_list_people_once_with_their_days_and_sheet(capsys):
    from utils.excel_reader import SHEET_KEY

    pridani = _row([100, "ВСПД"], pib="ШОСТИЙ Шостий Шостович", **{SHEET_KEY: "ПРИДАНІ"})
    br_module._print_warnings(
        {"ВСПД": [(DAYS[1], pridani), (DAYS[4], pridani)], "ПОВЕР": [(DAYS[2], _row([]))]},
        [(DAYS[1], _row([])), (DAYS[5], _row([])), (DAYS[3], pridani)], set(), [],
    )

    out = re.sub(r"\x1b\[[0-9;]*m", "", capsys.readouterr().out)
    assert "  «ВСПД»:\n    ШОСТИЙ Шостий Шостович (аркуш «ПРИДАНІ») - 02.11, 05.11\n" in out
    assert f"  «ПОВЕР»:\n    {PERSON} - 03.11\n" in out
    assert "без завдання 2 особи («___» у 3 абзацах) - впишіть у БЧС чи ОБЛІК.xlsx і згенеруйте ще раз. Дні входу:" in out
    assert f"  {PERSON} - 02.11, 06.11\n  ШОСТИЙ Шостий Шостович (аркуш «ПРИДАНІ») - 04.11\n" in out


@pytest.mark.parametrize("number, expected", [
    (1, "1 особа"), (2, "2 особи"), (4, "4 особи"), (5, "5 осіб"), (11, "11 осіб"), (12, "12 осіб"),
    (21, "21 особа"), (32, "32 особи"), (111, "111 осіб"),
])
def test_count_agrees_with_the_noun(number, expected):
    assert br_module._count(number, "особа", "особи", "осіб") == expected


def test_entry_exit_hints_are_purple(capsys):
    """Підказки БР "вхід вихід" - фіолетові (рішення користувача), не жовті."""
    br_module._print_warnings({"ВСПД": [(DAYS[1], _row([]))]}, [(DAYS[1], _row([]))], {"ТРИХЛІБ"}, ["31.10.2026"])

    lines = [line for line in capsys.readouterr().out.splitlines() if line.strip()]
    assert len(lines) == 7
    assert all(line.startswith("\x1b[35m") for line in lines), lines


def test_people_are_listed_in_ukrainian_alphabetical_order(capsys):
    rows = [_row([], pib=pib) for pib in ("Ємець Є Є", "ЯКИМЕНКО Я Я", "ІВАНЕНКО І І", "ДМИТРЕНКО Д Д", "Ґудзь Ґ Ґ")]

    br_module._print_warnings({}, [(DAYS[1], row) for row in rows], set(), [])

    out = re.sub(r"\x1b\[[0-9;]*m", "", capsys.readouterr().out)
    order = [line.split(" - ")[0].strip() for line in out.splitlines() if line.startswith("  ")]
    assert order == ["Ґудзь Ґ Ґ", "ДМИТРЕНКО Д Д", "Ємець Є Є", "ІВАНЕНКО І І", "ЯКИМЕНКО Я Я"]


def test_documents_of_a_day_come_together(monkeypatch, tmp_path, capsys):
    """generate_day: БР дня, а за ним витяг з ЖБД того самого дня (пункт 6 - про вчорашнє БР)."""
    _install(monkeypatch, tmp_path, {"01.11.2026": {"бат": "15"}, "02.11.2026": {"бат": "16"}})
    rows = [
        _row([30, 100, 170]),
        _row([100, 100, 100], pib="ПЕРШИЙ Перший Першович", position="Командир батальйону", rank="підполковник"),
        _row([100, 100, 100], pib="ДРУГИЙ Другий Другович", position="Начальник штабу", rank="майор"),
    ]
    documents = br_module.EntryExitDocuments(rows, DAYS[:3], [], "НАЗВА", "", lambda pib, day: "оборона")

    documents.generate_before(DAYS[1])  # 01.11 - "останній день попереднього місяця" цього тесту
    for day in DAYS[1:3]:
        print(f"--- {day:%d.%m}")
        documents.generate_day(day)
    assert documents.finish() == 2

    out = re.sub(r"\x1b\[[0-9;]*m", "", capsys.readouterr().out)
    assert [line.strip() for line in out.splitlines() if line.endswith(".docx") or line.startswith("---")] == [
        "№15 вхід вихід 01.11.2026.docx", "Витяг з ЖБД для БР - №15 01.11.2026 вхід вихід.docx",
        "--- 02.11", "№16 вхід вихід 02.11.2026.docx", "Витяг з ЖБД для БР - №16 02.11.2026 вхід вихід.docx",
        "--- 03.11", "Витяг з ЖБД для БР - №16 03.11.2026 вхід вихід.docx",
    ]


# ---------------------------------------------------------------- питання в терміналі


def test_entry_exit_question_only_in_br_modes(monkeypatch):
    import user_input

    asked = []
    monkeypatch.setattr(user_input, "_ask_yes_no", lambda message, default: asked.append((message, default)) or True)

    assert user_input._ask_entry_exit(user_input.RUN_MODE_REPORT_ONLY) is False
    assert asked == []
    assert user_input._ask_entry_exit(user_input.RUN_MODE_BR_ONLY) is True
    assert asked == [("Чи будуть бойові розпорядження на вхід/вихід?", False)]


@pytest.mark.parametrize("entry_exit, question", [
    (False, "Зчитати обрану папку з документами (для номерів БАТ / БЗ)?"),
    (True, "Зчитати обрану папку з документами (для номерів БАТ / БЗ / вхід-вихід)?"),
])
def test_folder_question_mentions_entry_exit_when_asked(monkeypatch, entry_exit, question):
    import user_input

    asked, synced = [], []
    monkeypatch.setattr(user_input, "_ask_yes_no", lambda message, default: asked.append(message) or True)
    monkeypatch.setattr(user_input, "pick_folder", lambda *a, **kw: "папка")
    monkeypatch.setattr(user_input, "sync_document_numbers_from_folder", lambda *a, **kw: synced.append(kw))

    user_input._sync_document_numbers_if_requested(user_input.RUN_MODE_ALL, entry_exit)

    assert asked == [question]
    assert ("number_of_documents_brs_entry_exit" in synced[0]) is entry_exit


def test_bchs_days_are_entries_and_the_last_day_of_the_month(monkeypatch):
    import user_input
    from datetime import date

    monkeypatch.setattr(user_input, "ENTRY_EXIT_STATUSES", STATUSES)
    rows = [_row([30, 100, 100, "ВП"]), _row([100, 170, 170, 170], pib="ДРУГИЙ Другий Другович")]

    # вихід (03.11 -> 04.11) БЧС не потребує; 04.11 - останній день місяця
    assert user_input._bchs_days(rows, DAYS[:4], today=date(2026, 12, 1)) == [DAYS[1], DAYS[3]]
    # місяць ще триває - замість останнього дня сьогоднішній, майбутніх днів немає
    assert user_input._bchs_days(rows, DAYS[:4], today=date(2026, 11, 3)) == [DAYS[1], DAYS[2]]


def test_signal_failure_leaves_tasks_as_they_are(monkeypatch, capsys):
    import user_input

    fetched = []
    monkeypatch.setattr(user_input, "_ask_yes_no", lambda message, default: True)
    monkeypatch.setattr(user_input, "ENTRY_EXIT_STATUSES", STATUSES)
    monkeypatch.setattr(user_input, "write_tasks", lambda *a: pytest.fail("ОБЛІК не мав змінюватись"))

    def fetch(days, directory, group, subdivisions):
        fetched.append(days)
        raise user_input.SignalFetchError("у Signal не знайдено групу «Група».")

    monkeypatch.setattr(user_input, "fetch_bchs_for_days", fetch)
    rows = [_row([30, 100, 100, "ВП"])]

    user_input._update_tasks_from_signal_if_requested({"Табель": rows}, DAYS[:4])

    assert fetched == [[DAYS[1], DAYS[3]]]
    assert "БЧС з Signal не отримано" in capsys.readouterr().out
