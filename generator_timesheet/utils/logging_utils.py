from colorama import Fore, Style

# Звірки рапортів і відомостей підрозділів - власним кольором, щоб їх було
# видно серед решти (рішення користувача 25.12.2026: "не червоний, не зелений,
# не сірий, не синій і не жовтий" - ті вже зайняті повідомленнями, питаннями й
# звичайним текстом). Світлий відтінок: темний на чорному тлі погано видно.
PURPLE = Fore.LIGHTMAGENTA_EX


# Лише ASCII й кирилиця в text: символ "⚠" колись валив увесь скрипт з
# UnicodeEncodeError, бо консоль користувача в cp1251, а не UTF-8. Колір і
# так достатньо виділяє повідомлення.
def print_green(text):
    print(Fore.GREEN + text + Style.RESET_ALL)


def print_red(text):
    print(Fore.RED + text + Style.RESET_ALL)


def print_yellow(text):
    """Попередження, а не помилка."""
    print(Fore.YELLOW + text + Style.RESET_ALL)


def print_purple(text):
    """Усе, що кажуть звірки рапортів і відомостей підрозділів (PURPLE)."""
    print(PURPLE + text + Style.RESET_ALL)
