from colorama import Fore, Style

from utils import run_report

# Колір каже, що це за повідомлення (прохання користувача 28.12.2026: "все
# жовте, однотипне, важко зрозуміти, що і де"):
#   зелений   - зроблено або все збігається;
#   жовтий    - значення різні чи щось не так в ОБЛІК: вирішувати користувачу;
#   блакитний - помилка в чужій книзі чи файлі: просити того, хто їх веде;
#   синій     - чогось ще немає, треба лише зачекати;
#   сірий     - довідка, можна не читати;
#   фіолетовий - звірки рапортів і відомостей підрозділів;
#   червоний  - лише справжній збій (файл не записано, Signal недоступний).
# Де дивитись (where) - після "->" звичайним кольором, щоб не зливалося з тим,
# що сталося.

# Звірки рапортів і відомостей підрозділів - власним кольором, щоб їх було
# видно серед решти (рішення користувача 25.12.2026: "не червоний, не зелений,
# не сірий, не синій і не жовтий" - ті вже зайняті повідомленнями, питаннями й
# звичайним текстом). Світлий відтінок: темний на чорному тлі погано видно.
PURPLE = Fore.LIGHTMAGENTA_EX


# Лише ASCII й кирилиця в text: символ "⚠" колись валив увесь скрипт з
# UnicodeEncodeError, бо консоль користувача в cp1251, а не UTF-8. Колір і
# так достатньо виділяє повідомлення.
#
# Поки збирається підсумок запуску (utils/run_report.py), повідомлення не
# виводяться, а лише запам'ятовуються (на випадок помилки); червоне видно одразу й потрапляє в
# розділ "Не вдалося".
def _print(color, text, where):
    captured = run_report.capture(f"{text} -> {where}" if where else text)
    if captured and color != Fore.RED:
        return
    print(color + text + Style.RESET_ALL + (f" -> {where}" if where else ""))
    if color == Fore.RED:
        run_report.add(run_report.FAILED, text, where)


def print_green(text, where=""):
    """Зроблено."""
    _print(Fore.GREEN, text, where)


def print_red(text, where=""):
    """Збій."""
    _print(Fore.RED, text, where)


def print_yellow(text, where=""):
    """Попередження, а не помилка: користувачу є що вирішити."""
    _print(Fore.YELLOW, text, where)


def print_cyan(text, where=""):
    """Помилка в чужій книзі чи файлі, а не в ОБЛІК."""
    _print(Fore.LIGHTCYAN_EX, text, where)


def print_blue(text, where=""):
    """Чогось ще немає."""
    _print(Fore.LIGHTBLUE_EX, text, where)


def print_grey(text, where=""):
    """Довідка."""
    _print(Fore.LIGHTBLACK_EX, text, where)


def print_purple(text, where=""):
    """Усе, що кажуть звірки рапортів і відомостей підрозділів (PURPLE)."""
    _print(PURPLE, text, where)


def print_plain(text):
    """Рядок без кольору - подробиця під повідомленням."""
    if not run_report.capture(text):
        print(text)


def print_heading(text):
    """Назва частини роботи: під нею - лише її повідомлення."""
    if not run_report.capture(f"=== {text} ==="):
        _print_title(text)


def _print_title(text):
    print(f"\n{Style.BRIGHT}{Fore.WHITE}=== {text} ==={Style.RESET_ALL}")


def print_rows(rows):
    """Рядки (назва, значення) під повідомленням - значення одне під одним."""
    width = max((len(name) for name, _value in rows), default=0)
    for name, value in rows:
        print_plain(f"    {name.ljust(width)}  {value}")


def print_step(text):
    """Що програма робить зараз - лише коли повідомлення складаються в
    підсумок (інакше видно їх самі)."""
    if run_report.capture(f"{text}..."):
        print(f"{Fore.LIGHTBLACK_EX}{text}...{Style.RESET_ALL}")


# Розділи підсумку в порядку дій: (розділ, назва, колір, чи це кроки з номером).
_REPORT_SECTIONS = (
    (run_report.FAILED, "Не вдалося", Fore.RED, False),
    (run_report.DONE, "Зроблено", Fore.GREEN, False),
    (run_report.YOURS, "Зробіть ви", Fore.YELLOW, True),
    (run_report.THEIRS, "Попросіть інших", Fore.LIGHTCYAN_EX, True),
    (run_report.WAITING, "Поки чекаємо", Fore.LIGHTBLUE_EX, False),
)


def print_report(report, title):
    """Підсумок запуску (utils/run_report.py). Кроки "Зробіть ви" й "Попросіть
    інших" пронумеровані поспіль - це порядок дій."""
    _print_title(title)
    number = 0
    for section, heading, color, numbered in _REPORT_SECTIONS:
        items = report.section(section)
        if not items:
            continue
        print(f"\n{Style.BRIGHT}{color}{heading}:{Style.RESET_ALL}")
        for item in items:
            number += numbered
            mark = f"  {number}. " if numbered else "  - "
            where = f" -> {item.where}" if item.where else ""
            print(f"{mark}{item.color or color}{item.text}{Style.RESET_ALL}{where}")
            for line in item.lines:
                print(f"{' ' * len(mark)}{line}")
    if not any(report.section(name) for name in (run_report.FAILED, run_report.YOURS, run_report.THEIRS)):
        print(f"\n{Fore.GREEN}Робити нічого не треба.{Style.RESET_ALL}")
