"""Смуга прогресу (utils/logging_utils.py::ProgressBar)."""
import sys
from pathlib import Path

sys.path.append(str(Path(__file__).resolve().parent.parent))

import pytest
from colorama import Fore, Style

from utils import logging_utils
from utils.logging_utils import ProgressBar, print_yellow


def _last_frame(out):
    """Те, що видно на екрані в рядку смуги: текст після останнього \\r."""
    return out.split("\r")[-1]


def test_progress_bar_shows_percent_of_the_done_work(capsys):
    with ProgressBar("Рапорт: ", total=20) as progress:
        progress.advance(5)
        assert _last_frame(capsys.readouterr().out) == "Рапорт: [######------------------] 25%"
        progress.advance(10)
        assert _last_frame(capsys.readouterr().out) == "Рапорт: [##################------] 75%"

    assert capsys.readouterr().out.endswith("Рапорт: [########################] 100%\n")


def test_progress_bar_never_goes_past_100_percent(capsys):
    with ProgressBar("", total=2) as progress:
        progress.advance(5)
        assert _last_frame(capsys.readouterr().out).endswith("] 100%")


def test_messages_are_printed_above_the_bar(capsys):
    """Попередження під час генерації - окремим рядком над смугою, а смуга
    малюється знову під ним (не "приклеюється" до тексту попередження)."""
    with ProgressBar("Рапорт: ", total=4) as progress:
        progress.advance(1)
        capsys.readouterr()
        print_yellow("⚠ Немає підстави")
        out = capsys.readouterr().out  # ще до 100% наприкінці with

    lines = out.split("\n")
    assert lines[0].endswith(Fore.YELLOW + "⚠ Немає підстави" + Style.RESET_ALL)
    assert lines[0].startswith("\r" + " " * len("Рапорт: [######------------------] 25%") + "\r")
    assert _last_frame(lines[1]) == "Рапорт: [######------------------] 25%"


def test_messages_are_unchanged_without_a_bar(capsys):
    print_yellow("текст")

    assert capsys.readouterr().out == Fore.YELLOW + "текст" + Style.RESET_ALL + "\n"


def test_exception_clears_the_bar_and_releases_it(capsys):
    with pytest.raises(RuntimeError):
        with ProgressBar("Рапорт: ", total=4) as progress:
            progress.advance(1)
            raise RuntimeError("збій")

    out = capsys.readouterr().out
    assert not out.endswith("%")
    assert "100%" not in out
    assert logging_utils._active_bar is None
