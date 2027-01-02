from colorama import Fore, Style

from utils.logging_utils import (
    print_blue,
    print_cyan,
    print_green,
    print_grey,
    print_heading,
    print_purple,
    print_red,
    print_rows,
    print_yellow,
)


def test_each_printer_colors_its_text(capsys):
    print_green("готово")
    print_red("помилка")
    print_yellow("попередження")
    print_purple("звірка підрозділів")
    print_cyan("помилка в книзі")
    print_blue("ще немає")
    print_grey("довідка")

    lines = capsys.readouterr().out.splitlines()
    colors = (Fore.GREEN, Fore.RED, Fore.YELLOW, Fore.LIGHTMAGENTA_EX, Fore.LIGHTCYAN_EX, Fore.LIGHTBLUE_EX,
              Fore.LIGHTBLACK_EX)
    assert len(set(colors)) == len(colors)
    texts = ("готово", "помилка", "попередження", "звірка підрозділів", "помилка в книзі", "ще немає", "довідка")
    assert lines == [f"{color}{text}{Style.RESET_ALL}" for color, text in zip(colors, texts, strict=True)]


def test_place_to_look_at_is_not_colored(capsys):
    """Що сталося - кольором, де дивитись - звичайним текстом після "->"."""
    print_yellow("Розбіжностей: 2", "mis_match.xlsx, аркуш «Альфа»")

    assert capsys.readouterr().out == f"{Fore.YELLOW}Розбіжностей: 2{Style.RESET_ALL} -> mis_match.xlsx, аркуш «Альфа»\n"


def test_heading_stands_apart_and_rows_are_aligned(capsys):
    print_heading("Люди на 30")
    print_rows([("Альфа", "6 з 7"), ("Друга рота", "0 з 2")])
    print_rows([])

    empty, heading, *rows = capsys.readouterr().out.splitlines()
    assert empty == "" and "=== Люди на 30 ===" in heading
    assert rows == ["    Альфа       6 з 7", "    Друга рота  0 з 2"]
