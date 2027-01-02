"""Підсумок запуску (utils/run_report.py): поки він збирається, повідомлення не
виводяться, а наприкінці видно, що зроблено, що робити вам і кого про що
просити (прохання користувача 28.12.2026)."""

import pytest
from colorama import Fore, Style

from utils import run_report
from utils.logging_utils import (
    print_heading,
    print_red,
    print_report,
    print_rows,
    print_step,
    print_yellow,
)


def _plain(text):
    for code in (Fore.RED, Fore.GREEN, Fore.YELLOW, Fore.LIGHTCYAN_EX, Fore.LIGHTBLUE_EX, Fore.LIGHTBLACK_EX,
                 Fore.LIGHTMAGENTA_EX, Fore.WHITE, Style.BRIGHT, Style.RESET_ALL):
        text = text.replace(code, "")
    return text


def test_messages_go_to_the_log_and_only_a_failure_is_seen_at_once(capsys):
    report = run_report.RunReport()

    with run_report.collecting(report):
        print_step("Формую ОБЛІК")
        print_heading("Люди на 30")
        print_yellow("Бракує людей: 1", "десь")
        print_rows([("Альфа", "6 з 7")])
        print_red("Файл не записано")

    assert _plain(capsys.readouterr().out).splitlines() == ["Формую ОБЛІК...", "Файл не записано"]
    assert report.log == ["Формую ОБЛІК...", "=== Люди на 30 ===", "Бракує людей: 1 -> десь", "    Альфа  6 з 7",
                          "Файл не записано"]
    assert [(item.section, item.text) for item in report.items] == [(run_report.FAILED, "Файл не записано")]


def test_without_collecting_everything_is_printed_as_before(capsys):
    print_step("Формую ОБЛІК")  # кроки видно лише замість повідомлень
    print_yellow("Бракує людей: 1")
    run_report.add(run_report.YOURS, "нікуди")

    assert _plain(capsys.readouterr().out).splitlines() == ["Бракує людей: 1"]


def test_an_unexpected_error_shows_what_was_collected(capsys):
    with pytest.raises(KeyError):
        with run_report.collecting(run_report.RunReport()):
            print_yellow("Бракує людей: 1")
            raise KeyError("x")

    assert "Бракує людей: 1" in capsys.readouterr().out
    assert run_report.capture("після помилки") is False


def test_the_summary_lists_the_actions_in_order_with_one_numbering(capsys):
    report = run_report.RunReport()
    with run_report.collecting(report):
        run_report.add(run_report.WAITING, "Свіжої книги «ЦВС»: 1 людина")
        run_report.add(run_report.THEIRS, "Командирам: записів - 2", "готовий текст: файл.txt", order=1)
        run_report.add(run_report.YOURS, "Перевірте вручну записів: 3", "перевірка.txt", order=2)
        run_report.add(run_report.YOURS, "Вирішіть: 1 людина", "mis_match.xlsx", lines=["оберіть"], order=1)
        run_report.add(run_report.DONE, "Записано: ОБЛІК.xlsx", "output")
        run_report.add(run_report.THEIRS, "Виправте дати", order=3, color=Fore.LIGHTMAGENTA_EX)

    print_report(report, "Підсумок за 27.12.2026")

    out = capsys.readouterr().out
    assert _plain(out).splitlines() == [
        "", "=== Підсумок за 27.12.2026 ===",
        "", "Зроблено:", "  - Записано: ОБЛІК.xlsx -> output",
        "", "Зробіть ви:",
        "  1. Вирішіть: 1 людина -> mis_match.xlsx", "     оберіть",
        "  2. Перевірте вручну записів: 3 -> перевірка.txt",
        "", "Попросіть інших:",
        "  3. Командирам: записів - 2 -> готовий текст: файл.txt",
        "  4. Виправте дати",
        "", "Поки чекаємо:", "  - Свіжої книги «ЦВС»: 1 людина",
    ]
    assert f"  3. {Fore.LIGHTCYAN_EX}Командирам" in out and f"  4. {Fore.LIGHTMAGENTA_EX}Виправте" in out


def test_the_summary_says_when_there_is_nothing_to_do(capsys):
    report = run_report.RunReport()
    with run_report.collecting(report):
        run_report.add(run_report.DONE, "Записано: ОБЛІК.xlsx")

    print_report(report, "Підсумок")

    assert "Робити нічого не треба." in capsys.readouterr().out


def test_a_copy_keeps_what_was_found_before():
    fetched = run_report.RunReport()
    with run_report.collecting(fetched):
        run_report.add(run_report.THEIRS, "Надішліть файли")

    report = fetched.copy()
    with run_report.collecting(report):
        run_report.add(run_report.YOURS, "Вирішіть")

    assert [item.text for item in fetched.items] == ["Надішліть файли"]
    assert [item.text for item in report.items] == ["Надішліть файли", "Вирішіть"]
