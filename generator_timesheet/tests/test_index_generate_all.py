import os
from datetime import date, datetime, timedelta
from types import SimpleNamespace

import pytest
from colorama import Fore, Style
from openpyxl import Workbook

import index
from constants import ADDON_BOOK_KINDS, REPORT_DIR
from content.ignore_marks import IGNORE_TABLE, Mark, Problem
from content.mismatch_workbook import REVIEW_SHEET_TITLE
from content.payment_mismatch_checker import write_mismatch_report
from content.review_sheet import write_review_sheet
from utils import run_report
from utils.logging_utils import print_yellow
from content.signal_reports import SyncResult
from generators.check_addon_mismatches import AddonCheckResult

_FETCH_DATE = date(2026, 11, 20)
_ALL_BOOKS = list(index._BOOK_STEPS)
_BOOK61, _CVS = "check_addons:book61", "check_addons:cvs"


@pytest.fixture(autouse=True)
def _oblik(monkeypatch, tmp_path):
    """index.py не дивиться на справжній resources/ОБЛІК.xlsx (чи відкритий він
    в Excel і коли збережений): тут свій, ще не створений."""
    path = str(tmp_path / "ОБЛІК.xlsx")
    monkeypatch.setattr(index, "PERSONEL_LIST_FILE_NAME", path)
    return path


def _memory_book(monkeypatch, tmp_path):
    """Книга налаштувань, куди index.py запише галочки й винятки."""
    path = str(tmp_path / "НАЛАШТУВАННЯ.xlsx")
    if not os.path.exists(path):
        Workbook().save(path)
    monkeypatch.setattr(index, "MEMORY_BOOK_FILE_NAME", path)
    return path


def _run_main(monkeypatch, tmp_path, choice, steps=(), opened=index.OPEN_NOTHING, addons=("book61.xlsm",), reports=(),
              applied=True, saved=None):
    """index.main() з підставленими відповідями: choice - пункт меню "Що
    зробити?", steps - позначені галочки, opened - відповідь (чи кілька
    поспіль) на "Що відкрити?"; addons - книги resources/addons; reports - дати рапортів у
    resources/report; applied False - файл розбіжностей лишили відкритим;
    saved - відповідь на "Зберегли?" (None - такого питання не має бути).
    Повертає події в тому порядку, як їх побачить користувач (надруковане -
    (колір, текст))."""
    events = []
    monkeypatch.setattr(index, "report_dates", lambda report_dir: list(reports))
    monkeypatch.setattr(index, "MISMATCH_REPORT_FILE_NAME", str(tmp_path / "mis_match.xlsx"))
    _memory_book(monkeypatch, tmp_path)

    def ask_recent_date(message, today):
        events.append("дата")
        return _FETCH_DATE

    def ask_checked(message, choices):
        # Рядок - заголовок групи, пара - "усі книги".
        ticks = [choice for choice in choices if not isinstance(choice, str) and len(choice) == 3]
        events.append(("галочки", [value for _name, value, checked in ticks if checked]))
        return [value for _name, value, _checked in ticks if value in steps]

    answers = iter([opened] if isinstance(opened, str) else opened)

    def menu(message, choices, default):
        events.append((message, [item["value"] for item in choices], default))
        return choice if message == "Що зробити?" else next(answers)

    def ask_yes_no(text, default):
        if saved is None:
            pytest.fail("зайве питання")
        events.append(("питання", text))
        return saved

    monkeypatch.setattr(index, "ask_recent_date", ask_recent_date)
    monkeypatch.setattr(index, "oblik_days", lambda: (date(2026, 10, 31), date(2026, 11, 30)))
    monkeypatch.setattr(index, "ask_yes_no", ask_yes_no)
    monkeypatch.setattr(index, "ask_checked", ask_checked)
    monkeypatch.setattr(index, "ListPrompt", lambda **kwargs: SimpleNamespace(execute=lambda: menu(**kwargs)))
    monkeypatch.setattr(index, "_sync_reports_from_signal", lambda day: events.append(("рапорти до", day)))
    monkeypatch.setattr(index, "_fetch_bchs_files", lambda day: events.append(("БЧС за", day)))
    monkeypatch.setattr(index, "_fetch_unit_documents", lambda day: events.append(("підрозділи за", day)))
    monkeypatch.setattr(index, "_apply_ignore_marks", lambda: events.append("ігнорувати") or applied)
    monkeypatch.setattr(index, "clear_output_directory", lambda path: events.append("очистити output"))
    monkeypatch.setattr(index, "_generate_all", lambda day, chosen: events.append(
        ("згенерувати все", day, sorted(chosen))))
    monkeypatch.setattr(index, "open_file", lambda path: events.append("відкрити mis_match"))
    monkeypatch.setattr(index, "open_folder", lambda path: events.append("відкрити output"))
    monkeypatch.setattr(index, "_backup_resources_and_output", lambda: events.append("зберегти"))
    monkeypatch.setattr(index, "addon_files", lambda: list(addons))
    for name, color in (("print_yellow", "жовтим"), ("print_blue", "синім"), ("print_grey", "сірим")):
        monkeypatch.setattr(index, name, lambda text, where="", color=color: events.append((color, text)))
    monkeypatch.setattr(index, "print_heading", lambda text: events.append(("заголовок", text)))
    try:
        index.main()
    except SystemExit:
        events.append("кінець")
    return events


_MENU = ("Що зробити?", [index.GENERATE_ALL, index.STOP_SCRIPT], index.GENERATE_ALL)
_FETCHES = [index.FETCH_REPORTS, index.FETCH_BCHS, index.FETCH_UNIT_DOCUMENTS]
_NOTHING_TO_OPEN = ("Що відкрити?", [index.OPEN_OUTPUT, index.SAVE_COPY, index.OPEN_NOTHING], index.OPEN_NOTHING)


def test_main_asks_everything_at_the_start_and_only_what_to_open_at_the_end(monkeypatch, tmp_path):
    """Рішення користувача 28.12.2026 (колись 10-14 питань, частина посеред
    роботи): дата, "Розпочати", один список з галочками, а наприкінці - що
    відкрити. Дата одна: рапорти й відомості - до неї включно, файли БЧС і
    документи підрозділів - за неї. "Ігнорувати" з минулого mis_match.xlsx
    читається до очищення output/."""
    steps = [*_FETCHES, _BOOK61, index.CHECK_PAYMENT_RULES]
    events = _run_main(monkeypatch, tmp_path, index.GENERATE_ALL, steps=steps)

    assert events == [
        "дата", _MENU, ("галочки", [index.CHECK_PAYMENT_RULES]), ("заголовок", "Файли з Signal"),
        ("рапорти до", _FETCH_DATE), ("БЧС за", _FETCH_DATE), ("підрозділи за", _FETCH_DATE),
        "ігнорувати", "очистити output",
        ("згенерувати все", _FETCH_DATE, sorted(steps)),
        _NOTHING_TO_OPEN,
    ]


def test_stop_script_leaves_the_output_alone(monkeypatch, tmp_path):
    assert _run_main(monkeypatch, tmp_path, index.STOP_SCRIPT) == ["дата", _MENU, "кінець"]


def test_ticks_are_remembered_for_the_next_run(monkeypatch, tmp_path):
    """Рішення користувача: "Галочки з пам'яттю"; уперше стоїть лише перевірка
    виплат."""
    first = _run_main(monkeypatch, tmp_path, index.GENERATE_ALL, steps=[index.FETCH_BCHS, _CVS])
    second = _run_main(monkeypatch, tmp_path, index.GENERATE_ALL, steps=[index.CHECK_UNIT_REPORTS])
    third = _run_main(monkeypatch, tmp_path, index.GENERATE_ALL)

    assert [events[2] for events in (first, second, third)] == [
        ("галочки", [index.CHECK_PAYMENT_RULES]), ("галочки", [index.FETCH_BCHS, _CVS]),
        ("галочки", [index.CHECK_UNIT_REPORTS])]


def test_the_payment_check_stays_ticked_until_the_user_unticks_it(monkeypatch, tmp_path):
    """Прохання користувача 30.12.2026: додати в список, чи перевіряти "Виплати -
    посада і ВЛК". Доти вона робилась щоразу, тож уперше галочка стоїть; знята -
    лишається знятою, поставлена знову - стоїть."""
    runs = [_run_main(monkeypatch, tmp_path, index.GENERATE_ALL, steps=steps) for steps in (
        [], [index.CHECK_PAYMENT_RULES], [index.CHECK_PAYMENT_RULES])]

    assert [events[2] for events in runs] == [
        ("галочки", [index.CHECK_PAYMENT_RULES]), ("галочки", []), ("галочки", [index.CHECK_PAYMENT_RULES])]
    assert ("згенерувати все", _FETCH_DATE, []) in runs[0]
    assert ("згенерувати все", _FETCH_DATE, [index.CHECK_PAYMENT_RULES]) in runs[2]


def test_every_book_has_its_own_tick_under_the_addons_heading(monkeypatch, tmp_path):
    """Прохання користувача 28.12.2026: обирати, з якими книгами звіряти."""
    asked = []
    monkeypatch.setattr(index, "addon_files", lambda: ["book61.xlsm"])
    monkeypatch.setattr(index, "ask_checked", lambda message, choices: asked.extend(choices) or [])

    index._ask_steps()

    names = [choice if isinstance(choice, str) else choice[0] for choice in asked]
    start = names.index("Звірити ОБЛІК з книгами addons:") + 1
    assert asked[start] == ("усі книги", tuple(_ALL_BOOKS))
    assert names[start + 1:start + 1 + len(ADDON_BOOK_KINDS)] == list(ADDON_BOOK_KINDS.values())
    assert [name for name in names if name.endswith(":")] == [
        "Отримати з Signal:", "Звірити ОБЛІК з книгами addons:", "Перевірити за книгами addons:",
        "Звірити за обрану дату:"]
    assert asked[asked.index("Перевірити за книгами addons:") + 1] == (
        "Виплати - посада і ВЛК", index.CHECK_PAYMENT_RULES, True)


def test_ticked_books():
    assert index._ticked_books([index.FETCH_BCHS]) == ()
    assert index._ticked_books([_CVS, _BOOK61]) == ("book61", "cvs")
    assert index._ticked_books([index.CHECK_ADDONS]) == tuple(ADDON_BOOK_KINDS)


def test_without_addon_books_their_ticks_are_not_offered_but_not_forgotten(monkeypatch, tmp_path):
    """Немає книг у resources/addons - немає й галочок для них, лише підказка
    додати папку addons для додаткової перевірки (рішення користувача).
    З'являться книги - галочки стоятимуть, як і стояли."""
    steps = [_CVS, index.CHECK_PAYMENT_RULES]
    _run_main(monkeypatch, tmp_path, index.GENERATE_ALL, steps=steps)
    without = _run_main(monkeypatch, tmp_path, index.GENERATE_ALL, steps=steps, addons=())
    again = _run_main(monkeypatch, tmp_path, index.GENERATE_ALL)

    assert without[2:4] == [("галочки", []), ("синім", index._NO_ADDONS_NOTE)]
    assert ("згенерувати все", _FETCH_DATE, []) in without
    assert again[2] == ("галочки", steps)
    assert index._NO_ADDONS_NOTE == r"Немає книг в resources\addons додайте папку з книгами для додаткової перевірки."


def test_open_report_that_stays_open_stops_before_clearing_the_output(monkeypatch, tmp_path):
    events = _run_main(monkeypatch, tmp_path, index.GENERATE_ALL, applied=False)

    assert events[-2:] == ["ігнорувати", "кінець"] and "очистити output" not in events


@pytest.mark.parametrize("opened, event", [
    (index.OPEN_OUTPUT, ["відкрити output"]),
    (index.SAVE_COPY, ["зберегти"]), (index.OPEN_NOTHING, []),
])
def test_what_to_open_is_asked_once_with_the_report_first(monkeypatch, tmp_path, opened, event):
    (tmp_path / "mis_match.xlsx").write_bytes(b"")

    events = _run_main(monkeypatch, tmp_path, index.GENERATE_ALL, opened=opened)

    question = events.index(("Що відкрити?", [index.OPEN_REPORT, index.OPEN_OUTPUT, index.SAVE_COPY, index.OPEN_NOTHING],
                             index.OPEN_REPORT))
    assert events[question + 1:] == event


_AFTER_REPORT = ("Що далі?", [index.APPLY_IGNORE, index.OPEN_REPORT, index.OPEN_OUTPUT, index.SAVE_COPY,
                              index.OPEN_NOTHING], index.APPLY_IGNORE)


def test_ignore_marks_are_applied_at_once_without_a_new_run(monkeypatch, tmp_path):
    """Відкрив файл, обрав "Ігнорувати", закрив - і все перегенеровано вже з
    винятками: без дати, галочок і Signal."""
    (tmp_path / "mis_match.xlsx").write_bytes(b"")

    events = _run_main(monkeypatch, tmp_path, index.GENERATE_ALL, steps=[_CVS],
                       opened=[index.OPEN_REPORT, index.APPLY_IGNORE, index.OPEN_NOTHING])

    generation = ("згенерувати все", _FETCH_DATE, [_CVS])
    first = ("Що відкрити?", [index.OPEN_REPORT, index.OPEN_OUTPUT, index.SAVE_COPY, index.OPEN_NOTHING], index.OPEN_REPORT)
    assert events[events.index(generation) + 1:] == [
        first, "відкрити mis_match", _AFTER_REPORT, "ігнорувати", "очистити output", generation, first]


@pytest.mark.parametrize("saved", [True, False])
def test_oblik_open_in_excel_is_asked_to_be_saved_before_every_generation(monkeypatch, tmp_path, _oblik, saved):
    """Реальний випадок 30.12.2026: виправив ОБЛІК, обрав "Записати
    «Ігнорувати» й перегенерувати", а взято старий файл - незбережене в Excel з
    диска не видно. Відкритий ОБЛІК - питання перед кожною генерацією, ще до
    отримання файлів; "ні" - нічого не робиться."""
    (tmp_path / "mis_match.xlsx").write_bytes(b"")
    monkeypatch.setattr(index, "_is_open_elsewhere", lambda path: path == _oblik)

    events = _run_main(monkeypatch, tmp_path, index.GENERATE_ALL, steps=[index.FETCH_BCHS], saved=saved,
                       opened=[index.OPEN_REPORT, index.APPLY_IGNORE, index.OPEN_NOTHING])

    asked = [event for event in events if isinstance(event, tuple) and event[0] == "питання"]
    assert all("відкритий в Excel" in text and "Зберегли" in text for _kind, text in asked)
    generation = ("згенерувати все", _FETCH_DATE, [index.FETCH_BCHS])
    if saved:
        assert len(asked) == 2 and events.count(generation) == 2
        assert events.index(asked[0]) < events.index(("БЧС за", _FETCH_DATE))
    else:
        assert events[-2:] == [asked[0], "кінець"] and generation not in events
        assert ("БЧС за", _FETCH_DATE) not in events and "очистити output" not in events


def test_refusing_to_save_oblik_keeps_the_previous_result(monkeypatch, tmp_path):
    """ОБЛІК відкрили вже після першої генерації й відповіли "ні" - повторної
    немає, output/ з mis_match.xlsx лишається."""
    (tmp_path / "mis_match.xlsx").write_bytes(b"")
    events = []
    monkeypatch.setattr(index, "MISMATCH_REPORT_FILE_NAME", str(tmp_path / "mis_match.xlsx"))
    answers = iter([index.OPEN_REPORT, index.APPLY_IGNORE, index.OPEN_NOTHING])
    monkeypatch.setattr(index, "ListPrompt", lambda **kwargs: SimpleNamespace(execute=lambda: next(answers)))
    monkeypatch.setattr(index, "open_file", lambda path: events.append("відкрити"))
    monkeypatch.setattr(index, "_is_open_elsewhere", lambda path: True)
    monkeypatch.setattr(index, "ask_yes_no", lambda text, default: events.append("питання") and False)
    monkeypatch.setattr(index, "_run_checks", lambda *_args: pytest.fail("не має викликатися"))

    index._ask_what_to_open(_FETCH_DATE, [])

    assert events == ["відкрити", "питання"]


def test_summary_says_when_the_used_oblik_was_saved(monkeypatch, _oblik):
    """Видно, яку версію ОБЛІК.xlsx взято; файл читається перед кожною
    генерацією."""
    _fake_generators(monkeypatch)
    Workbook().save(_oblik)
    report = run_report.RunReport()

    for saved in (datetime(2026, 12, 30, 17, 6), datetime(2026, 12, 30, 17, 45)):
        os.utime(_oblik, (saved.timestamp(), saved.timestamp()))
        with run_report.collecting(report):
            index._generate_all(_FETCH_DATE, ())

    assert [item.text for item in report.section(run_report.DONE) if "прочитано" in item.text] == [
        "ОБЛІК.xlsx прочитано - збережений 30.12 о 17:06", "ОБЛІК.xlsx прочитано - збережений 30.12 о 17:45"]


def test_report_left_open_applies_nothing(monkeypatch, tmp_path):
    (tmp_path / "mis_match.xlsx").write_bytes(b"")
    events = []
    monkeypatch.setattr(index, "MISMATCH_REPORT_FILE_NAME", str(tmp_path / "mis_match.xlsx"))
    answers = iter([index.OPEN_REPORT, index.APPLY_IGNORE, index.OPEN_NOTHING])
    monkeypatch.setattr(index, "ListPrompt", lambda **kwargs: SimpleNamespace(execute=lambda: next(answers)))
    monkeypatch.setattr(index, "open_file", lambda path: events.append("відкрити"))
    monkeypatch.setattr(index, "_apply_ignore_marks", lambda: False)
    for name in ("clear_output_directory", "_generate_all"):
        monkeypatch.setattr(index, name, lambda *_args: pytest.fail("не має викликатися"))

    index._ask_what_to_open(_FETCH_DATE, [])

    assert events == ["відкрити"]


def test_menu_has_only_two_items():
    """Рішення користувача 25.12.2026: лише генерація з усіма перевірками
    (першою, типово) і зупинка скрипта."""
    assert index._GENERATE_CHOICES == [
        {"name": "Розпочати генерацію з перевіркою", "value": index.GENERATE_ALL},
        {"name": "Зупинити скрипт", "value": index.STOP_SCRIPT},
    ]


@pytest.mark.parametrize("reports, schedules, checked", [
    (False, False, []), (True, False, ["рапорти"]), (False, True, ["відомості"]),
    (True, True, ["рапорти", "відомості"]),
])
def test_only_the_chosen_unit_checks_run(monkeypatch, reports, schedules, checked):
    """Без жодної звірки не читаються й файли БЧС: генерація швидша."""
    done, read = [], []
    monkeypatch.setattr(index, "roster_people", lambda: {})
    monkeypatch.setattr(index, "snapshot_people", lambda snapshot: {})
    monkeypatch.setattr(index, "read_information_unit_snapshot", lambda path: read.append(path) or ({}, []))
    monkeypatch.setattr(index, "_check_unit_reports", lambda *_args: done.append("рапорти"))
    monkeypatch.setattr(index, "_check_unit_schedules", lambda *_args: done.append("відомості"))

    index._check_unit_documents(_FETCH_DATE, reports, schedules)

    assert done == checked and bool(read) == bool(checked)


def _fake_generators(monkeypatch):
    """Генератори "Розпочати генерацію з перевіркою" без файлів; повертає список
    подій у тому порядку, як їх побачить користувач."""
    events = []
    monkeypatch.setattr(index, "_check_unit_documents", lambda *args: events.append(("звірка підрозділів", *args)))
    monkeypatch.setattr(index, "_check_addon_mismatches_in", lambda *args: events.append(("звірка з addons", *args)))
    monkeypatch.setattr(index, "_report_mis_match", lambda: events.append(("підсумок mis_match",)))
    monkeypatch.setattr(index, "addon_files", lambda: [])
    monkeypatch.setattr(index, "generate_timesheet", lambda output_file_name, until=None: ("стройова.xlsx", []))
    monkeypatch.setattr(index, "generate_payments_timesheet",
                        lambda until=None, check_payment_rules=True: ("виплати.xlsx", [], None))
    monkeypatch.setattr(index, "generate_rop_vop_statement",
                        lambda output_file_name, until=None: (output_file_name, 3, None))
    monkeypatch.setattr(index, "_check_minimum_on_30_in",
                        lambda path, until=None: events.append(("мінімум на 30", path)))
    return events


def test_generate_all_counts_on_30_up_to_the_date_chosen_at_the_start(monkeypatch):
    """Рішення користувача: "на 30" - з 1-го числа до дати, обраної на старті
    (і червоні ПІБ в ОБЛІК для виплат, і підрахунок у терміналі). Рапорти -
    теж лише по неї в усіх трьох генераторах (рішення користувача - одна дата
    на все; реальний випадок: обрано 22.12, а "Потребує ручної перевірки"
    показував записи з рапорту 23.12, що лишився з попереднього запуску)."""
    _fake_generators(monkeypatch)
    seen = {}

    def generator(until=None, check_payment_rules=True):
        seen["ОБЛІК для виплат"] = until
        return "виплати.xlsx", [], None

    def personnel(output_file_name, until=None):
        seen["стройовий ОБЛІК"] = until
        return "стройова.xlsx", []

    def statement(output_file_name, until=None):
        seen["Відомість"] = until
        return output_file_name, 3, None

    monkeypatch.setattr(index, "generate_payments_timesheet", generator)
    monkeypatch.setattr(index, "generate_timesheet", personnel)
    monkeypatch.setattr(index, "generate_rop_vop_statement", statement)
    monkeypatch.setattr(index, "_check_minimum_on_30_in", lambda path, until=None: seen.update(підрахунок=until))

    index._generate_all(date(2026, 12, 8), ())

    assert seen == {"ОБЛІК для виплат": date(2026, 12, 8), "підрахунок": date(2026, 12, 8),
                    "стройовий ОБЛІК": date(2026, 12, 8), "Відомість": date(2026, 12, 8)}


def test_main_says_once_that_reports_after_the_chosen_date_are_not_used(monkeypatch, tmp_path):
    """Рапорт пізніший за обрану дату (лишився з попереднього запуску) - один
    сірий рядок перед генерацією; рапорти по обрану дату - нічого."""
    later = [_FETCH_DATE + timedelta(days=1), _FETCH_DATE + timedelta(days=2)]
    events = _run_main(monkeypatch, tmp_path, index.GENERATE_ALL,
                       reports=[_FETCH_DATE - timedelta(days=1), _FETCH_DATE, *later])

    generation = ("згенерувати все", _FETCH_DATE, [])
    assert events[events.index("очистити output") + 1:events.index(generation) + 1] == [
        ("сірим", f"Рапорти за {later[0]:%d.%m}, {later[1]:%d.%m} пізніші за обрану дату {_FETCH_DATE:%d.%m.%Y} - "
                   "не враховано."),
        generation,
    ]
    assert not any(isinstance(event, tuple) and event[0] == "сірим"
                   for event in _run_main(monkeypatch, tmp_path, index.GENERATE_ALL, reports=[_FETCH_DATE]))


def test_generate_all_runs_only_the_ticked_checks_and_ends_with_the_report(monkeypatch):
    """Підсумок по mis_match.xlsx - останнім: тоді в ньому аркуші всіх звірок."""
    day = date(2026, 12, 15)
    events = _fake_generators(monkeypatch)

    index._generate_all(day, [])
    assert events == [("мінімум на 30", "виплати.xlsx"), ("звірка підрозділів", day, False, False, False),
                      ("підсумок mis_match",)]

    events.clear()
    index._generate_all(day, [_CVS, index.CHECK_UNIT_REPORTS, index.SHOW_OUTSIDERS])
    assert events[1:] == [("звірка з addons", "виплати.xlsx", day, ("cvs",)),
                          ("звірка підрозділів", day, True, False, True), ("підсумок mis_match",)]


@pytest.mark.parametrize("steps, addons, checked, warned", [
    ([index.CHECK_PAYMENT_RULES, _CVS], ["book61.xlsm"], True, False),
    ([_CVS], ["book61.xlsm"], False, True),
    # Книг немає - галочки не пропонували, тож і нагадувати про неї нічого.
    ([], [], False, False),
])
def test_the_payment_check_runs_only_when_ticked(monkeypatch, steps, addons, checked, warned):
    """Без галочки виплати не лише не перевіряються, а й не виправляються - про
    це рядок у підсумку."""
    _fake_generators(monkeypatch)
    monkeypatch.setattr(index, "addon_files", lambda: addons)
    seen = []

    def payments(until=None, check_payment_rules=True):
        seen.append(check_payment_rules)
        return "виплати.xlsx", [], None

    monkeypatch.setattr(index, "generate_payments_timesheet", payments)
    report = run_report.RunReport()

    with run_report.collecting(report):
        index._generate_all(date(2026, 12, 15), steps)

    assert seen == [checked]
    assert ("«Виплати - посада і ВЛК» без галочки: не перевірено й виплати не виправлено"
            in [item.text for item in report.section(run_report.WAITING)]) is warned


def test_locked_oblik_skips_only_the_checks_that_need_it(monkeypatch):
    events = _fake_generators(monkeypatch)
    printed = _capture_prints(monkeypatch)

    def locked(until=None, check_payment_rules=True):
        raise PermissionError("ОБЛІК.xlsx відкритий")

    monkeypatch.setattr(index, "generate_payments_timesheet", locked)

    index._generate_all(date(2026, 12, 15), [_BOOK61])

    assert [event[0] for event in events] == ["звірка підрозділів", "підсумок mis_match"]
    assert printed["червоним"] == ["ОБЛІК.xlsx відкритий"]
    assert "не звірено" in printed["жовтим"][0]


def _mismatch(pib):
    return {
        "file_name": "БЧС 1 АБВ 20.11.xlsx", "roster_pib_raw": pib, "file_pib_raw": pib, "roster_pidrozdil": "1 абв",
        "file_pidrozdil": "1 абв", "roster_posada": "Посада1", "file_posada": "Посада1", "roster_zvannya": "сержант",
        "file_zvannya": "сержант", "dates": {_FETCH_DATE: ("РВЗ", "ППД")},
    }


def test_the_run_ends_with_one_list_of_actions(monkeypatch, tmp_path, capsys):
    """Прохання користувача 28.12.2026: "все на купу" - замість суцільних
    повідомлень видно лише, що виправити самому й кому що надіслати. Окремих
    файлів з повідомленнями немає - тексти під таблицями (29.12.2026)."""
    report_path = str(tmp_path / "mis_match.xlsx")
    monkeypatch.setattr(index, "MISMATCH_REPORT_FILE_NAME", report_path)
    monkeypatch.setattr(index, "clear_output_directory", lambda path: None)
    monkeypatch.setattr(index, "report_dates", lambda report_dir: [])
    monkeypatch.setattr(index, "addon_files", lambda: [])
    monkeypatch.setattr(index, "_apply_ignore_marks", lambda: True)
    monkeypatch.setattr(index, "_check_minimum_on_30_in", lambda path, until=None: None)
    monkeypatch.setattr(index, "generate_timesheet", lambda output_file_name, until=None: ("стройова.xlsx", []))
    monkeypatch.setattr(index, "generate_rop_vop_statement",
                        lambda output_file_name, until=None: (None, None, report_path))

    def payments(until=None, check_payment_rules=True):
        write_review_sheet(REVIEW_SHEET_TITLE, [{
            "reason": "Невідомий заголовок.", "pib_raw": "ПЕРШИЙ Перший Перший", "report_date": _FETCH_DATE,
        }], report_path)
        write_mismatch_report([_mismatch("ДРУГИЙ Другий Другий")], report_path)
        print_yellow("Розбіжностей ОБЛІК з файлами БЧС: 1")
        return "виплати.xlsx", [], None

    monkeypatch.setattr(index, "generate_payments_timesheet", payments)

    assert index._run_checks(_FETCH_DATE, [], run_report.RunReport())

    out = capsys.readouterr().out
    for color in (Fore.GREEN, Fore.YELLOW, Fore.LIGHTCYAN_EX, Fore.LIGHTBLACK_EX, Fore.WHITE, Style.BRIGHT,
                  Style.RESET_ALL):
        out = out.replace(color, "")
    assert out.splitlines() == [
        "Формую ОБЛІК і Відомість...",
        "", f"=== Підсумок за {_FETCH_DATE:%d.%m.%Y} ===",
        "", "Зроблено:", f"  - Записано: стройова.xlsx, виплати.xlsx -> {index.OUTPUT_DIR}",
        "", "Зробіть ви:",
        f"  1. Не б'ється - виправте ОБЛІК чи інший файл, хибне позначте «Ігнорувати» -> {report_path}",
        "     Розбіжності БЧС - 1 людина",
        "     Ручна перевірка - записів: 1",
        "", "Попросіть інших:",
        f"  2. Надішліть тексти з-під таблиць: «Розбіжності БЧС» -> {report_path}",
    ]


@pytest.mark.parametrize("failed, text", [
    (False, "mis_match.xlsx немає: усе, що звірялось, б'ється."),
    (True, "mis_match.xlsx немає, але звірено не все (див. нижче)."),
])
def test_without_the_report_file_everything_matches(monkeypatch, tmp_path, failed, text):
    monkeypatch.setattr(index, "MISMATCH_REPORT_FILE_NAME", str(tmp_path / "mis_match.xlsx"))
    report = run_report.RunReport()

    with run_report.collecting(report):
        if failed:
            run_report.add(run_report.FAILED, "Книгу не прочитано")
        index._report_mis_match()

    assert [item.text for item in report.section(run_report.DONE)] == [text]
    assert not report.section(run_report.YOURS) and not report.section(run_report.THEIRS)


def _marks_in_the_report(monkeypatch, tmp_path, marks=(Mark(IGNORE_TABLE, "BCHS", "ПЕРШИЙ Перший Перший",
                                                          _FETCH_DATE, _FETCH_DATE),), added=("один запис",)):
    """mis_match.xlsx з позначками marks; повертає виклики add_ignore_marks і
    перечитування винятків."""
    report = tmp_path / "mis_match.xlsx"
    report.write_bytes(b"")
    monkeypatch.setattr(index, "MISMATCH_REPORT_FILE_NAME", str(report))
    _memory_book(monkeypatch, tmp_path)
    calls = []
    monkeypatch.setattr(index, "read_marks", lambda path, problems: list(marks) if marks is not None else None)
    monkeypatch.setattr(index.project_settings, "add_ignore_marks",
                        lambda path, chosen: calls.append(("вписати", path, chosen)) or list(added))
    monkeypatch.setattr(index.constants, "reload_ignore_lists", lambda: calls.append(("перечитати",)))
    return calls


def test_chosen_ignore_marks_go_into_the_settings_book(monkeypatch, tmp_path):
    calls = _marks_in_the_report(monkeypatch, tmp_path)
    report = run_report.RunReport()

    with run_report.collecting(report):
        assert index._apply_ignore_marks()

    assert [call[0] for call in calls] == ["вписати", "перечитати"]
    assert calls[0][1] == index.MEMORY_BOOK_FILE_NAME
    assert [(item.text, item.lines) for item in report.section(run_report.DONE)] == [
        ("«Ігнорувати» вписано в налаштування, записів: 1", ("один запис",))]


@pytest.mark.parametrize("marks", [(), None], ids=["nothing-chosen", "unreadable"])
def test_report_without_marks_changes_nothing(monkeypatch, tmp_path, marks):
    calls = _marks_in_the_report(monkeypatch, tmp_path, marks=marks)

    assert index._apply_ignore_marks()

    assert calls == []


def test_typed_days_that_were_not_taken_are_reported(monkeypatch, tmp_path):
    calls = _marks_in_the_report(monkeypatch, tmp_path)

    def read(path, problems):
        problems.append(Problem("book61", "ПЕРШИЙ Перший Перший", "29.1"))
        return []

    monkeypatch.setattr(index, "read_marks", read)
    printed = _capture_prints(monkeypatch)
    report = run_report.RunReport()

    with run_report.collecting(report):
        assert index._apply_ignore_marks()

    assert calls == []
    (item,) = report.section(run_report.YOURS)
    assert item.lines == ("ПЕРШИЙ Перший Перший, аркуш «book61»: 29.1",)
    assert "ПЕРШИЙ Перший Перший, аркуш «book61»: 29.1" in printed["жовтим"][0]


def test_marks_that_cannot_be_written_stop_before_the_output_is_cleared(monkeypatch, tmp_path):
    _marks_in_the_report(monkeypatch, tmp_path)
    printed = _capture_prints(monkeypatch)

    def refuse(path, chosen):
        raise ValueError("книга з помилкою")

    monkeypatch.setattr(index.project_settings, "add_ignore_marks", refuse)

    assert not index._apply_ignore_marks()
    assert printed["червоним"] == ["книга з помилкою"]


@pytest.mark.parametrize("closed", [True, False])
def test_report_open_in_excel_is_asked_to_be_closed(monkeypatch, tmp_path, closed):
    """Відкритий mis_match.xlsx не дав би записати новий - і весь запуск
    пропав би наприкінці."""
    _marks_in_the_report(monkeypatch, tmp_path, marks=())
    states, asked = [True, False], []
    monkeypatch.setattr(index, "_is_open_elsewhere", lambda path: states.pop(0))
    monkeypatch.setattr(index, "ask_yes_no", lambda text, default: asked.append(text) or closed)

    assert index._apply_ignore_marks() == closed
    assert len(asked) == 1 and "відкритий в Excel" in asked[0]


def test_addon_check_gets_the_reports_to_see_statuses_behind_numbers(monkeypatch):
    """Без рапортів звірка готового ОБЛІК для виплат не знає, що за числом 10:
    ВД, ППД чи БЗВП."""
    calls = []

    def fake_check(path, **kwargs):
        calls.append((path, kwargs))
        return AddonCheckResult([], [], None, ["book61.xlsm"], [], [])

    monkeypatch.setattr(index, "check_addon_mismatches_file", fake_check)

    index._check_addon_mismatches_in("виплати.xlsx", kinds=("cvs",))

    assert calls == [("виплати.xlsx", {"report_dir": REPORT_DIR, "until": None, "kinds": ("cvs",)})]


def test_addon_check_passes_the_chosen_date_and_prints_the_checked_days(monkeypatch):
    calls, printed = [], []
    monkeypatch.setattr(index, "print_green", printed.append)

    def fake_check(path, **kwargs):
        calls.append(kwargs["until"])
        return AddonCheckResult([], [], None, ["book61.xlsm"], [], [],
                                checked_days=(date(2026, 11, 30), date(2026, 12, 8)))

    monkeypatch.setattr(index, "check_addon_mismatches_file", fake_check)

    index._check_addon_mismatches_in("ОБЛІК.xlsx", date(2026, 12, 8))

    assert calls == [date(2026, 12, 8)]
    assert printed[0] == "Звірено: book61 - дні з 30.11.2026 по 08.12.2026."


def test_date_question_says_it_is_also_the_end_of_the_checks():
    """Рішення користувача: дата на старті - не лише отримання файлів, а й
    кінець перевірок ОБЛІК, тож питання перейменовано."""
    assert index._DATE_QUESTION == (
        "Оберіть дату, по яку включно отримати файли й перевірити ОБЛІК (БЧС - за цю дату)"
    )


def _capture_prints(monkeypatch):
    """Надруковане за кольорами; зелене не збирається."""
    printed = {}
    for name, color in (("print_red", "червоним"), ("print_yellow", "жовтим"), ("print_cyan", "блакитним"),
                        ("print_blue", "синім"), ("print_grey", "сірим")):
        texts = printed[color] = []
        monkeypatch.setattr(index, name, lambda text, where="", texts=texts: texts.append(text))
    monkeypatch.setattr(index, "print_green", lambda text, where="": None)
    return printed


def test_missing_book_is_only_a_blue_note_in_the_addon_check(monkeypatch):
    """Рішення користувача: файлу немає - звіряємо без нього. Це не помилка, але
    видно, що саме не звірялось."""
    printed = _capture_prints(monkeypatch)
    monkeypatch.setattr(index, "check_addon_mismatches_file", lambda path, **kwargs: AddonCheckResult(
        [], [], None, ["book61.xlsm"], [], [], ("ЦВС", "журнал лікування"),
    ))

    index._check_addon_mismatches_in("ОБЛІК.xlsx")

    assert printed["червоним"] == printed["жовтим"] == []
    assert [("ЦВС, журнал лікування" in text and "звірено без них" in text) for text in printed["синім"]] == [True]


def test_books_without_a_tick_are_named_in_grey(monkeypatch):
    """Видно, що про ці книги мовчать навмисно, - навіть коли позначеної
    книги в теці немає."""
    for checked in ([r"addons\book61.xlsm"], []):
        printed = _capture_prints(monkeypatch)
        monkeypatch.setattr(index, "check_addon_mismatches_file", lambda path, checked=checked, **kwargs: AddonCheckResult(
            [], [], None, checked, [], [], unticked_books=("ЦВС", "ОБЛІК ППП"),
        ))

        index._check_addon_mismatches_in("ОБЛІК.xlsx")

        assert printed["сірим"] == ["Без галочки, тож розбіжностей не показано: ЦВС, ОБЛІК ППП."]


def test_mismatches_are_counted_per_book_with_short_names(monkeypatch, capsys):
    """Назва файлу журналу лікування займала в терміналі цілий рядок."""
    long_name = "ЖУРНАЛ обліку військовослужбовців на лікуванні"
    record = {"roster_pib_raw": "ПЕРШИЙ Перший Перший", "addon_pib_raw": "ПЕРШИЙ Перший Перший", "misspelled": [],
              "dates": {_FETCH_DATE: ("РВЗ", "ШП")}}
    dated = {"source_file": long_name, "source_sheet": "2026", "pib_raw": "ДРУГИЙ Другий Другий",
             "start_date": date(2026, 11, 5), "end_date": date(2026, 11, 1)}
    monkeypatch.setattr(index, "check_addon_mismatches_file", lambda path, **kwargs: AddonCheckResult(
        [{**record, "source_file": long_name}, {**record, "source_file": long_name}, {**record, "source_file": "book61"}],
        [], "mis_match.xlsx", ["book61.xlsm", long_name + ".xlsx"], [], [dated],
        book_names={long_name: "журнал лікування", "book61": "book61"},
    ))

    index._check_addon_mismatches_in("ОБЛІК.xlsx")

    out = capsys.readouterr().out
    assert long_name not in out
    assert out.splitlines()[2:] == [
        f"{Fore.GREEN}Звірено: book61, журнал лікування - жодного дня Табеля до обраної дати.{Style.RESET_ALL}",
        f"{Fore.LIGHTCYAN_EX}Помилкові дати в книгах: 1 (кінець раніше за початок або пізніше за сьогодні більш ніж на "
        f"{index.ADDON_IMPLAUSIBLE_FUTURE_DAYS} дн.). Розбіжності через них хибні - виправте в книзі:{Style.RESET_ALL}",
        "    журнал лікування, аркуш «2026»: ДРУГИЙ Другий Другий, 05.11.2026-01.11.2026",
        f"{Fore.YELLOW}Статуси не збігаються, записів: 3{Style.RESET_ALL} -> mis_match.xlsx, окремий аркуш на кожну книгу",
        "    журнал лікування  2",
        "    book61            1",
    ]


def test_name_only_difference_is_not_counted_as_a_period_mismatch(monkeypatch):
    printed = _capture_prints(monkeypatch)
    name_only = {"source_file": "book61", "dates": {}, "misspelled": [{"pib_raw": "ПЕРШИЙ Перший Перши"}],
                 "roster_pib_raw": "ПЕРШИЙ Перший Перший", "addon_pib_raw": "ПЕРШИЙ Перший Перши"}
    monkeypatch.setattr(index, "check_addon_mismatches_file", lambda path, **kwargs: AddonCheckResult(
        [name_only], [], "mis_match.xlsx", ["book61.xlsm"], [], [],
    ))

    index._check_addon_mismatches_in("ОБЛІК.xlsx")

    assert printed["блакитним"] == ["ПІБ у книзі написано інакше: 1 людина"] and printed["жовтим"] == []


def test_position_mismatches_are_reported_in_yellow(monkeypatch):
    printed = _capture_prints(monkeypatch)
    position = {"source_file": "book61", "roster_pib_raw": "ПЕРШИЙ Перший Перший", "roster_position": "Стрілець",
                "addon_position": "Водій"}
    monkeypatch.setattr(index, "check_addon_mismatches_file", lambda path, **kwargs: AddonCheckResult(
        [], [], "mis_match.xlsx", ["book61.xlsm"], [], [], position_mismatches=(position,),
    ))

    index._check_addon_mismatches_in("ОБЛІК.xlsx")

    (message,) = printed["жовтим"]
    assert message == "Посада в ОБЛІК не така, як на Алф1 (book61): 1 людина"


def test_all_books_in_place_print_no_note(monkeypatch):
    printed = _capture_prints(monkeypatch)
    monkeypatch.setattr(index, "check_addon_mismatches_file",
                        lambda path, **kwargs: AddonCheckResult([], [], None, ["book61.xlsm"], [], []))

    index._check_addon_mismatches_in("ОБЛІК.xlsx")

    assert not any(printed.values())


def test_unrecognized_addon_message_names_every_kind_of_book(monkeypatch):
    printed = _capture_prints(monkeypatch)

    index._print_unrecognized_addons(["resources/addons/щось.xlsx"])

    (message,) = printed["жовтим"]
    assert "щось.xlsx" in message and all(name in message for name in ADDON_BOOK_KINDS.values())


def test_missing_signal_files_are_one_blue_message_with_the_group_and_a_line_per_day(monkeypatch):
    """Рішення користувача: замість рядка на кожен відсутній файл - заголовок з
    назвою групи Signal (з великої літери) і по рядку на файл; відомість за
    день має в назві наступну дату."""
    monkeypatch.setattr(index, "REPORTS_SIGNAL_GROUP_NAME", "група підрозділу")
    result = SyncResult("відомості ВОП-РОП", "відомості ВОП-РОП", missing=[
        (date(2026, 11, 24), "ПідрозділВОП-РОП(ЛИСТОПАД) 25.11.2026.xlsx"),
        (date(2026, 11, 25), "ПідрозділВОП-РОП(ЛИСТОПАД) 26.11.2026.xlsx"),
    ])
    printed = _capture_prints(monkeypatch)
    monkeypatch.setattr(index, "sync_reports_and_schedules", lambda today: [result])

    index._sync_reports_from_signal(date(2026, 11, 25))

    assert printed["червоним"] == [] and printed["синім"] == [
        "В Signal у групі Група підрозділу, відомості ВОП-РОП немає:\n"
        " - файлу за 24.11.2026 - ПідрозділВОП-РОП(ЛИСТОПАД) 25.11.2026.xlsx (ні в Signal, ні в теці)\n"
        " - файлу за 25.11.2026 - ПідрозділВОП-РОП(ЛИСТОПАД) 26.11.2026.xlsx (ні в Signal, ні в теці)."
    ]


def _check_minimum_on_30(monkeypatch, capsys, check):
    """Рядки, які побачить користувач під заголовком після перевірки мінімуму
    на 30 (до дати 08.12.2026, обраної на старті)."""

    def fake_check(path, until):
        assert until == date(2026, 12, 8)
        return check

    monkeypatch.setattr(index, "check_minimum_on_30_file", fake_check)
    index._check_minimum_on_30_in("ОБЛІК.xlsx", date(2026, 12, 8))
    _empty, heading, *lines = capsys.readouterr().out.splitlines()
    assert "=== Люди на 30 ===" in heading
    return lines


def test_subdivisions_below_the_minimum_on_30_are_yellow(monkeypatch, capsys):
    """Рішення користувача: скільки людей на 30 з 1-го числа до обраної дати і
    кожен підрозділ, де їх менше, ніж зазначено ("6 з 7"), - жовтим. Це
    попередження, а не помилка."""
    from generators.generate_payments_timesheet import MinimumOn30Check

    short = [{"subdivision": "омега", "count": 6, "minimum": 7}, {"subdivision": "альфа", "count": 0, "minimum": 2}]
    lines = _check_minimum_on_30(monkeypatch, capsys, MinimumOn30Check(
        21, short, True, date(2026, 12, 1), date(2026, 12, 8), 20,
        [*short, {"subdivision": "гама", "count": 15, "minimum": 11}]))

    # Загалом людей більше за план, а в двох підрозділах бракує.
    assert lines == [
        f"{Fore.GREEN}З 01.12.2026 по 08.12.2026: 21 людина, за планом 20.{Style.RESET_ALL}",
        f"{Fore.YELLOW}Бракує людей у підрозділах: 2{Style.RESET_ALL}",
        "    омега  6 з 7",
        "    альфа  0 з 2",
        "    гама   15 з 11",
    ]


@pytest.mark.parametrize("omega, section, text", [
    # Реальне прохання користувача: показувати всіх, і тих, хто понад мінімум.
    (2, run_report.THEIRS, "Бракує людей на 30 у підрозділах: 1 (з 01.12.2026 по 31.12.2026: 9 людей, за планом 9)"),
    (7, run_report.DONE, "На 30 - з 01.12.2026 по 31.12.2026: 9 людей, за планом 9. У кожному підрозділі досить."),
])
def test_the_summary_lists_every_subdivision_on_30(monkeypatch, omega, section, text):
    """Прохання користувача 31.12.2026: у переліку - кожен підрозділ, а не лише
    де бракує; числа нестачі й пояснень під переліком немає."""
    from generators.generate_payments_timesheet import MinimumOn30Check

    rows = [{"subdivision": "омега", "count": omega, "minimum": 7}, {"subdivision": "альфа", "count": 7, "minimum": 2},
            {"subdivision": "штаб", "count": 1, "minimum": None}]
    check = MinimumOn30Check(9, rows[:1] if omega < 7 else [], True, date(2026, 12, 1), date(2026, 12, 31), 9, rows)
    monkeypatch.setattr(index, "check_minimum_on_30_file", lambda path, until: check)
    report = run_report.RunReport()

    with run_report.collecting(report):
        index._check_minimum_on_30_in("ОБЛІК.xlsx", date(2026, 12, 31))

    item, = report.section(section)
    assert item.text == text
    assert list(item.lines) == [f"омега - {omega} з 7", "альфа - 7 з 2", "штаб - 1 (мінімум не задано)"]


def test_every_subdivision_with_its_minimum_on_30_is_green(monkeypatch, capsys):
    from generators.generate_payments_timesheet import MinimumOn30Check

    lines = _check_minimum_on_30(monkeypatch, capsys, MinimumOn30Check(
        12, [], True, date(2026, 12, 1), date(2026, 12, 8), 11,
        [{"subdivision": "омега", "count": 12, "minimum": 11}]))

    assert lines == [f"{Fore.GREEN}З 01.12.2026 по 08.12.2026: 12 людей, за планом 11. У кожному підрозділі не менше, "
                     f"ніж треба."
                     f"{Style.RESET_ALL}", "    омега  12 з 11"]


def test_without_minimums_on_30_says_where_to_set_them(monkeypatch, capsys):
    from generators.generate_payments_timesheet import MinimumOn30Check

    lines = _check_minimum_on_30(monkeypatch, capsys, MinimumOn30Check(3, [], False, date(2026, 12, 1), date(2026, 12, 8)))

    assert lines[0] == f"{Fore.GREEN}З 01.12.2026 по 08.12.2026: 3 людини.{Style.RESET_ALL}"
    assert lines[1].startswith(Fore.LIGHTBLACK_EX) and 'таблиця "Підрозділи", колонка "Мінімум на 30"' in lines[1]
    assert len(lines) == 2


def test_people_word_agrees_with_the_number():
    assert [index.people_count(n) for n in (1, 2, 5, 11, 12, 21, 22, 25)] == [
        "1 людина", "2 людини", "5 людей", "11 людей", "12 людей", "21 людина", "22 людини", "25 людей",
    ]
