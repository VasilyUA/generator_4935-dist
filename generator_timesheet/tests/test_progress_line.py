"""Рядок ходу тривалої дії: скільки зроблено й скільки ще чекати."""

import io

from colorama import Style

import utils.progress_line as progress_line
from utils.logging_utils import PURPLE
from utils.progress_line import Eta, ProgressLine, format_wait, read_with_progress, render


class _Console(io.StringIO):
    def isatty(self):
        return True


def test_wait_is_shown_in_seconds_and_minutes():
    assert format_wait(None) == "оцінюю час"
    assert format_wait(0.4) == "майже готово"
    assert format_wait(35.2) == "лишилось ~35 с"
    assert format_wait(130) == "лишилось ~2 хв 10 с"
    assert format_wait(120) == "лишилось ~2 хв"


def test_line_has_a_bar_and_counts():
    assert render("Рапорти", 5, 10, 35, "|") == "| Рапорти: [##########----------] 5/10, лишилось ~35 с"
    assert render("Рапорти", 0, 0, None) == "Рапорти: [####################] 0/0, оцінюю час"
    assert render("Рапорти", 5, 10, 35).encode("cp1251")  # консоль користувача буває в cp1251


def test_wait_is_counted_separately_for_slow_and_quick_steps():
    eta = Eta({"скан": 2, "копія": 2})
    assert eta.remaining() is None  # ще жодного заміру
    eta.done("скан", 10.0)
    assert eta.remaining() is None  # для копій замірів ще немає
    eta.done("копія", 0.5)
    assert eta.remaining() == 10.0 + 0.5
    eta.done("скан", 20.0)
    eta.done("копія", 0.5)
    assert eta.remaining() == 0.0


def test_reading_files_reports_each_step():
    calls = []

    assert list(read_with_progress(["a", "b"], lambda *state: calls.append(state))) == ["a", "b"]

    assert [call[:2] for call in calls] == [(0, 2), (1, 2), (2, 2)]
    assert calls[0][2] is None and calls[-1][2] == 0.0
    assert list(read_with_progress(["a"], None)) == ["a"]


def test_line_is_redrawn_in_place_and_erased_at_the_end(monkeypatch):
    monkeypatch.setattr(progress_line, "_TICK_SECONDS", 3600)  # без перемальовування в тесті
    console = _Console()

    with ProgressLine("Рапорти", console) as line:
        line.show(0, 4, None)
        line.show(1, 4, 30)

    out = console.getvalue()
    assert out.startswith("\r| Рапорти: [--------------------] 0/4, оцінюю час")
    assert "\r| Рапорти: [#####---------------] 1/4, лишилось ~30 с" in out or \
        "\r| Рапорти: [#####---------------] 1/4, лишилось ~29 с" in out
    assert out.endswith("\r" + " " * len("| Рапорти: [#####---------------] 1/4, лишилось ~30 с") + "\r")
    assert "\n" not in out  # нічого не лишається в консолі


def test_colored_line_is_erased_like_a_plain_one(monkeypatch):
    """Коди кольору не займають місця на екрані: рядок стирається рівно на
    ширину тексту."""
    monkeypatch.setattr(progress_line, "_TICK_SECONDS", 3600)
    console = _Console()

    with ProgressLine("Рапорти", console, color=PURPLE) as line:
        line.show(0, 4, None)

    text = "| Рапорти: [--------------------] 0/4, оцінюю час"
    assert console.getvalue() == f"\r{PURPLE}{text}{Style.RESET_ALL}\r{' ' * len(text)}\r"


def test_nothing_is_printed_outside_a_console():
    output = io.StringIO()

    with ProgressLine("Рапорти", output) as line:
        line.show(1, 4, 30)

    assert output.getvalue() == ""
