from colorama import Fore

from utils.logging_utils import print_green, print_purple, print_red, print_yellow


def test_each_printer_colors_its_text(capsys):
    print_green("готово")
    print_red("помилка")
    print_yellow("попередження")
    print_purple("звірка підрозділів")

    lines = capsys.readouterr().out.splitlines()
    colors = (Fore.GREEN, Fore.RED, Fore.YELLOW, Fore.LIGHTMAGENTA_EX)
    assert [line.startswith(color) for line, color in zip(lines, colors, strict=True)] == [True] * 4
    texts = ("готово", "помилка", "попередження", "звірка підрозділів")
    assert [text in line for text, line in zip(texts, lines, strict=True)] == [True] * 4
