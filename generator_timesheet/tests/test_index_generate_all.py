from datetime import date, timedelta
from types import SimpleNamespace

import index
from constants import ADDON_BOOK_KINDS, REPORT_DIR
from content.signal_reports import SyncResult
from generators.check_addon_mismatches import AddonCheckResult

_FETCH_DATE = date(2026, 11, 20)


def _run_main(monkeypatch, choice, yes_to=(), addons=("book61.xlsm",), reports=()):
    """index.main() з підставленими відповідями: "Так" - на питання, що
    починаються з будь-якого з yes_to, решта - "Ні"; choice - пункт меню "Що
    зробити?"; addons - книги resources/addons; reports - дати рапортів у
    resources/report. Повертає події в тому порядку, як їх побачить
    користувач (жовте - ("жовтим", текст))."""
    events = []
    monkeypatch.setattr(index, "report_dates", lambda report_dir: list(reports))

    def ask_recent_date(message, today):
        events.append("дата")
        return _FETCH_DATE

    def ask_yes_no(question, default):
        events.append(question)
        return question.startswith(tuple(yes_to)) if yes_to else False

    def menu(**_kwargs):
        events.append("меню")
        return choice

    monkeypatch.setattr(index, "ask_recent_date", ask_recent_date)
    monkeypatch.setattr(index, "ask_yes_no", ask_yes_no)
    monkeypatch.setattr(index, "ListPrompt", lambda **kwargs: SimpleNamespace(execute=lambda: menu(**kwargs)))
    monkeypatch.setattr(index, "_sync_reports_from_signal", lambda day: events.append(("рапорти до", day)))
    monkeypatch.setattr(index, "_fetch_bchs_files", lambda day: events.append(("БЧС за", day)))
    monkeypatch.setattr(index, "_fetch_unit_documents", lambda day: events.append(("підрозділи за", day)))
    monkeypatch.setattr(index, "_check_unit_documents", lambda day: events.append(("звірка підрозділів", day)))
    monkeypatch.setattr(index, "clear_output_directory", lambda path: events.append("очистити output"))
    monkeypatch.setattr(index, "_generate_all", lambda fetch_date: events.append("згенерувати все") or [])
    monkeypatch.setattr(index, "open_folder", lambda path: events.append("відкрити output"))
    monkeypatch.setattr(index, "_backup_resources_and_output", lambda: events.append("зберегти"))
    monkeypatch.setattr(index, "addon_files", lambda: list(addons))
    monkeypatch.setattr(index, "print_yellow", lambda text: events.append(("жовтим", text)))
    try:
        index.main()
    except SystemExit:
        events.append("кінець")
    return events


def test_main_asks_one_date_first_and_uses_it_for_both_downloads(monkeypatch):
    """Рішення користувача: найперше - дата; рапорти й відомості - до неї
    включно, файли БЧС і документи підрозділів - за неї (окремого питання про
    дату немає)."""
    events = _run_main(monkeypatch, index.STOP_SCRIPT, yes_to=("Отримати",))

    assert events == [
        "дата",
        "Отримати файли resources/report та resources/schedule?", ("рапорти до", _FETCH_DATE),
        "Отримати файли БЧС?", ("БЧС за", _FETCH_DATE),
        "Отримати рапорти й відомості підрозділів?", ("підрозділи за", _FETCH_DATE),
        "меню", "кінець",
    ]


def test_menu_has_only_two_items():
    """Рішення користувача 25.12.2026: лише генерація з усіма перевірками
    (першою, типово) і зупинка скрипта."""
    assert index._GENERATE_CHOICES == [
        {"name": "Розпочати генерацію з перевіркою", "value": index.GENERATE_ALL},
        {"name": "Зупинити скрипт", "value": index.STOP_SCRIPT},
    ]


def test_opening_output_ends_the_script(monkeypatch):
    """Рішення користувача: "Відкрити output? Так" - кінець, без питання про
    збереження resources та output."""
    events = _run_main(monkeypatch, index.GENERATE_ALL, yes_to=("Відкрити output",))

    assert events[events.index("меню"):] == [
        "меню", "очистити output", "згенерувати все",
        "Здійснити звірку з addons?", "Відкрити output?", "відкрити output", "кінець",
    ]


def test_without_addon_books_there_is_no_addon_question_only_a_yellow_hint(monkeypatch):
    """Рішення користувача: папки resources/addons (чи книг у ній) немає -
    питання "Здійснити звірку з addons?" не ставиться, лише жовта підказка
    додати папку addons для додаткової перевірки."""
    events = _run_main(monkeypatch, index.GENERATE_ALL, addons=())

    assert events[events.index("згенерувати все") + 1:] == [
        ("жовтим", index._NO_ADDONS_NOTE), "Відкрити output?", "Зберегти resources та output в іншій папці?",
    ]
    assert index._NO_ADDONS_NOTE == r"Немає книг в resources\addons додайте папку з книгами для додаткової перевірки."


def _fake_generators(monkeypatch, payments_mismatch=None, schedule_mismatch=None, unit_mismatch=None):
    """Генератори "Розпочати генерацію з перевіркою" без файлів; повертає список подій у тому
    порядку, як їх побачить користувач. Звіти розбіжностей - "наявні" файли."""
    events = []
    reports = {path for path in (payments_mismatch, schedule_mismatch, unit_mismatch) if path}
    monkeypatch.setattr(index.os.path, "exists", lambda path: path in reports)
    monkeypatch.setattr(index, "_check_unit_documents",
                        lambda day: events.append(("звірка підрозділів", day)) or unit_mismatch)
    monkeypatch.setattr(index, "generate_timesheet", lambda output_file_name, until=None: ("стройова.xlsx", []))
    monkeypatch.setattr(index, "generate_payments_timesheet",
                        lambda until=None: ("виплати.xlsx", [], payments_mismatch))
    monkeypatch.setattr(index, "generate_rop_vop_statement",
                        lambda output_file_name, until=None: (None, None, schedule_mismatch) if schedule_mismatch
                        else (output_file_name, 3, None))
    monkeypatch.setattr(index, "_check_minimum_on_30_in",
                        lambda path, until=None: events.append(("мінімум на 30", path)))
    monkeypatch.setattr(index, "_open_if_confirmed", lambda path: events.append(("відкрити?", path)))
    return events


def test_generate_all_counts_on_30_up_to_the_date_chosen_at_the_start(monkeypatch):
    """Рішення користувача: "на 30" - з 1-го числа до дати, обраної на старті
    (і червоні ПІБ в ОБЛІК для виплат, і підрахунок у терміналі). Рапорти -
    теж лише по неї в усіх трьох генераторах (рішення користувача - одна дата
    на все; реальний випадок: обрано 22.12, а "Потребує ручної перевірки"
    показував записи з рапорту 23.12, що лишився з попереднього запуску)."""
    _fake_generators(monkeypatch)
    seen = {}

    def generator(until=None):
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

    index._generate_all(date(2026, 12, 8))

    assert seen == {"ОБЛІК для виплат": date(2026, 12, 8), "підрахунок": date(2026, 12, 8),
                    "стройовий ОБЛІК": date(2026, 12, 8), "Відомість": date(2026, 12, 8)}


def test_main_says_once_that_reports_after_the_chosen_date_are_not_used(monkeypatch):
    """Рапорт пізніший за обрану дату (лишився з попереднього запуску) - один
    жовтий рядок перед генерацією; рапорти по обрану дату - нічого."""
    later = [_FETCH_DATE + timedelta(days=1), _FETCH_DATE + timedelta(days=2)]
    events = _run_main(monkeypatch, index.GENERATE_ALL, reports=[_FETCH_DATE - timedelta(days=1), _FETCH_DATE, *later])

    assert events[events.index("очистити output") + 1:events.index("згенерувати все") + 1] == [
        ("жовтим", f"Рапорти за {later[0]:%d.%m}, {later[1]:%d.%m} пізніші за обрану дату {_FETCH_DATE:%d.%m.%Y} - "
                   "не враховано."),
        "згенерувати все",
    ]
    assert not any(isinstance(event, tuple) and event[0] == "жовтим" and "Рапорти" in event[1]
                   for event in _run_main(monkeypatch, index.GENERATE_ALL, reports=[_FETCH_DATE]))


def test_generate_all_asks_to_open_the_rop_vop_mismatch_report(monkeypatch):
    """Рішення користувача: після "N розбіжність(ей) у Відомості РОП/ВОП" -
    питання "Відкрити ...?" (у кінці, один раз - файл розбіжностей спільний)."""
    events = _fake_generators(monkeypatch, schedule_mismatch="output/mis_match.xlsx")

    obliks = index._generate_all(date(2026, 12, 15))

    assert events == [("мінімум на 30", "виплати.xlsx"), ("звірка підрозділів", date(2026, 12, 15)),
                      ("відкрити?", "output/mis_match.xlsx")]
    assert [path for _name, path in obliks] == ["виплати.xlsx", "стройова.xlsx"]


def test_generate_all_asks_once_at_the_end_after_the_unit_checks(monkeypatch):
    """Рішення користувача 15.12.2026: усі звіти розбіжностей - аркуші одного
    output/mis_match.xlsx, тож питання одне - після звірок рапортів і
    відомостей підрозділів (відкритий в Excel файл не дав би дописати
    наступні аркуші)."""
    events = _fake_generators(monkeypatch, payments_mismatch="output/mis_match.xlsx",
                              schedule_mismatch="output/mis_match.xlsx", unit_mismatch="output/mis_match.xlsx")

    index._generate_all(date(2026, 12, 15))

    assert events == [
        ("мінімум на 30", "виплати.xlsx"),
        ("звірка підрозділів", date(2026, 12, 15)),
        ("відкрити?", "output/mis_match.xlsx"),
    ]


def test_generate_all_does_not_offer_the_statement_itself(monkeypatch):
    events = _fake_generators(monkeypatch)

    index._generate_all(date(2026, 12, 15))

    assert events == [("мінімум на 30", "виплати.xlsx"), ("звірка підрозділів", date(2026, 12, 15))]


def test_addon_check_gets_the_reports_to_see_statuses_behind_numbers(monkeypatch):
    """Без рапортів звірка готового ОБЛІК для виплат не знає, що за числом 10:
    ВД, ППД чи БЗВП."""
    calls = []

    def fake_check(path, **kwargs):
        calls.append((path, kwargs))
        return AddonCheckResult([], [], None, ["book61.xlsm"], [], [])

    monkeypatch.setattr(index, "addon_files", lambda: ["book61.xlsm"])
    monkeypatch.setattr(index, "check_addon_mismatches_file", fake_check)

    index._check_addon_mismatches_in("виплати.xlsx")

    assert calls == [("виплати.xlsx", {"report_dir": REPORT_DIR, "until": None})]


def test_main_checks_addons_up_to_the_date_chosen_at_the_start(monkeypatch):
    """Рішення користувача: mis_match.xlsx - з першої дати Табеля (останній
    день попереднього місяця) по дату, обрану на старті."""
    seen = []
    monkeypatch.setattr(index, "_choose_and_check_addon_mismatches",
                        lambda generated, until=None: seen.append(("питання", until)))

    _run_main(monkeypatch, index.GENERATE_ALL, yes_to=("Здійснити звірку",))

    assert seen == [("питання", _FETCH_DATE)]


def test_addon_check_passes_the_chosen_date_and_prints_the_checked_days(monkeypatch):
    calls, printed = [], []
    monkeypatch.setattr(index, "addon_files", lambda: ["book61.xlsm"])
    monkeypatch.setattr(index, "print_green", printed.append)

    def fake_check(path, **kwargs):
        calls.append(kwargs["until"])
        return AddonCheckResult([], [], None, ["book61.xlsm"], [], [],
                                checked_days=(date(2026, 11, 30), date(2026, 12, 8)))

    monkeypatch.setattr(index, "check_addon_mismatches_file", fake_check)

    index._check_addon_mismatches_in("ОБЛІК.xlsx", date(2026, 12, 8))

    assert calls == [date(2026, 12, 8)]
    assert printed[0] == "Звірено з: book61.xlsm - дні з 30.11.2026 по 08.12.2026."


def test_date_question_says_it_is_also_the_end_of_the_checks():
    """Рішення користувача: дата на старті - не лише отримання файлів, а й
    кінець перевірок ОБЛІК, тож питання перейменовано."""
    assert index._DATE_QUESTION == (
        "Оберіть дату, по яку включно отримати файли й перевірити ОБЛІК (БЧС - за цю дату)"
    )


def _capture_prints(monkeypatch):
    printed = {"червоним": [], "жовтим": []}
    monkeypatch.setattr(index, "print_red", printed["червоним"].append)
    monkeypatch.setattr(index, "print_yellow", printed["жовтим"].append)
    monkeypatch.setattr(index, "print_green", lambda text: None)
    return printed


def test_missing_book_is_only_a_yellow_note_in_the_addon_check(monkeypatch):
    """Рішення користувача: файлу немає - звіряємо без нього. Це не помилка, але
    видно, що саме не звірялось."""
    printed = _capture_prints(monkeypatch)
    monkeypatch.setattr(index, "addon_files", lambda: ["book61.xlsm"])
    monkeypatch.setattr(index, "check_addon_mismatches_file", lambda path, **kwargs: AddonCheckResult(
        [], [], None, ["book61.xlsm"], [], [], ("ЦВС", "журнал лікування"),
    ))

    index._check_addon_mismatches_in("ОБЛІК.xlsx")

    assert printed["червоним"] == []
    assert [("ЦВС, журнал лікування" in text and "звірено без них" in text) for text in printed["жовтим"]] == [True]


def test_name_only_difference_is_not_counted_as_a_period_mismatch(monkeypatch):
    printed = _capture_prints(monkeypatch)
    monkeypatch.setattr(index, "addon_files", lambda: ["book61.xlsm"])
    monkeypatch.setattr(index, "_open_if_confirmed", lambda path: None)
    name_only = {"source_file": "book61", "dates": {}, "misspelled": [{"pib_raw": "ПЕРШИЙ Перший Перши"}],
                 "roster_pib_raw": "ПЕРШИЙ Перший Перший", "addon_pib_raw": "ПЕРШИЙ Перший Перши"}
    monkeypatch.setattr(index, "check_addon_mismatches_file", lambda path, **kwargs: AddonCheckResult(
        [name_only], [], "mis_match.xlsx", ["book61.xlsm"], [], [],
    ))

    index._check_addon_mismatches_in("ОБЛІК.xlsx")

    (message,) = printed["червоним"]
    assert "1 людей з іншим написанням ПІБ" in message and "періодів" not in message


def test_position_mismatches_are_reported_in_red(monkeypatch):
    printed = _capture_prints(monkeypatch)
    monkeypatch.setattr(index, "addon_files", lambda: ["book61.xlsm"])
    monkeypatch.setattr(index, "_open_if_confirmed", lambda path: None)
    position = {"source_file": "book61", "roster_pib_raw": "ПЕРШИЙ Перший Перший", "roster_position": "Стрілець",
                "addon_position": "Водій"}
    monkeypatch.setattr(index, "check_addon_mismatches_file", lambda path, **kwargs: AddonCheckResult(
        [], [], "mis_match.xlsx", ["book61.xlsm"], [], [], position_mismatches=(position,),
    ))

    index._check_addon_mismatches_in("ОБЛІК.xlsx")

    (message,) = printed["червоним"]
    assert "1 людей з ПОСАДОЮ в ОБЛІК" in message and "Невідповідності посади" in message


def test_all_books_in_place_print_no_note(monkeypatch):
    printed = _capture_prints(monkeypatch)
    monkeypatch.setattr(index, "addon_files", lambda: ["book61.xlsm"])
    monkeypatch.setattr(index, "check_addon_mismatches_file",
                        lambda path, **kwargs: AddonCheckResult([], [], None, ["book61.xlsm"], [], []))

    index._check_addon_mismatches_in("ОБЛІК.xlsx")

    assert printed == {"червоним": [], "жовтим": []}


def test_unrecognized_addon_message_names_every_kind_of_book(monkeypatch):
    printed = _capture_prints(monkeypatch)

    index._print_unrecognized_addons(["resources/addons/щось.xlsx"])

    (message,) = printed["червоним"]
    assert "щось.xlsx" in message and all(name in message for name in ADDON_BOOK_KINDS.values())


def test_missing_signal_files_are_one_red_message_with_the_group_and_a_line_per_day(monkeypatch):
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

    assert printed["червоним"] == [
        "В Signal у групі Група підрозділу, відомості ВОП-РОП немає:\n"
        " - файлу за 24.11.2026 - ПідрозділВОП-РОП(ЛИСТОПАД) 25.11.2026.xlsx (ні в Signal, ні в теці)\n"
        " - файлу за 25.11.2026 - ПідрозділВОП-РОП(ЛИСТОПАД) 26.11.2026.xlsx (ні в Signal, ні в теці)."
    ]


def _check_minimum_on_30(monkeypatch, check):
    """Що побачить користувач після перевірки мінімуму на 30 (до дати 08.12.2026,
    обраної на старті): [(колір, текст)] і файли, які запропоновано відкрити."""
    printed, asked = [], []

    def fake_check(path, until):
        assert until == date(2026, 12, 8)
        return check

    monkeypatch.setattr(index, "check_minimum_on_30_file", fake_check)
    monkeypatch.setattr(index, "print_red", lambda text: printed.append(("червоний", text)))
    monkeypatch.setattr(index, "print_green", lambda text: printed.append(("зелений", text)))
    monkeypatch.setattr(index, "print_yellow", lambda text: printed.append(("жовтий", text)))
    monkeypatch.setattr(index, "_open_if_confirmed", asked.append)
    index._check_minimum_on_30_in("ОБЛІК.xlsx", date(2026, 12, 8))
    return printed, asked


def test_subdivisions_below_the_minimum_on_30_are_yellow(monkeypatch):
    """Рішення користувача: жовтим - скільки людей на 30 з 1-го числа до
    обраної дати і кожен підрозділ, де їх менше, ніж зазначено ("6 з 7 очікуваних"). Це
    попередження, а не помилка: нічого не пропонується відкрити."""
    from generators.generate_payments_timesheet import MinimumOn30Check

    printed, asked = _check_minimum_on_30(monkeypatch, MinimumOn30Check(21, [
        {"subdivision": "омега", "count": 6, "minimum": 7}, {"subdivision": "альфа", "count": 0, "minimum": 2},
    ], True, date(2026, 12, 1), date(2026, 12, 8)))

    assert printed == [
        ("жовтий", "На 30 з 01.12.2026 по 08.12.2026: 21 людина."),
        ("жовтий", "омега: у підрозділі менше людей на 30, ніж зазначено - 6 з 7 очікуваних."),
        ("жовтий", "альфа: у підрозділі менше людей на 30, ніж зазначено - 0 з 2 очікуваних."),
    ]
    assert asked == []


def test_every_subdivision_with_its_minimum_on_30_is_green(monkeypatch):
    from generators.generate_payments_timesheet import MinimumOn30Check

    printed, _asked = _check_minimum_on_30(monkeypatch, MinimumOn30Check(12, [], True, date(2026, 12, 1), date(2026, 12, 8)))

    assert printed == [("жовтий", "На 30 з 01.12.2026 по 08.12.2026: 12 людей."),
                       ("зелений", "У кожному підрозділі людей на 30 з 01.12.2026 по 08.12.2026 не менше, ніж зазначено.")]


def test_without_minimums_on_30_says_where_to_set_them(monkeypatch):
    from generators.generate_payments_timesheet import MinimumOn30Check

    printed, _asked = _check_minimum_on_30(monkeypatch, MinimumOn30Check(3, [], False, date(2026, 12, 1), date(2026, 12, 8)))

    assert printed[0] == ("жовтий", "На 30 з 01.12.2026 по 08.12.2026: 3 людини.")
    assert printed[1][0] == "жовтий" and 'таблиця "Підрозділи", колонка "Мінімум на 30"' in printed[1][1]
    assert len(printed) == 2


def test_people_word_agrees_with_the_number():
    assert [f"{n} {index._people_word(n)}" for n in (1, 2, 5, 11, 12, 21, 22, 25)] == [
        "1 людина", "2 людини", "5 людей", "11 людей", "12 людей", "21 людина", "22 людини", "25 людей",
    ]
