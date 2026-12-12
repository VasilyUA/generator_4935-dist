from colorama import Fore, Style

# Рядок ProgressBar, що зараз на екрані (None - немає): повідомлення
# print_red/print_yellow/print_green/print_purple друкуються НАД ним, а сам рядок
# перемальовується під ними - попередження не "приклеюються" до смуги.
_active_bar = None


def _print_message(text):
    if _active_bar is not None:
        _active_bar.clear()
    print(text)
    if _active_bar is not None:
        _active_bar.draw()


def print_red(s):
    _print_message(Fore.RED + s + Style.RESET_ALL)


def print_yellow(s):
    _print_message(Fore.YELLOW + s + Style.RESET_ALL)


def print_green(s):
    _print_message(Fore.GREEN + s + Style.RESET_ALL)


def print_purple(s):
    """Фіолетовим - підказки БР "вхід вихід" (кому бракує завдання, відмінки,
    номери, статуси без тексту) і дні без БЧС у Signal (рішення користувача):
    щоб їх було видно окремо від решти жовтих попереджень."""
    _print_message(Fore.MAGENTA + s + Style.RESET_ALL)


def _bar_text(prefix, current, total, bar_width=24):
    percent = 100 if total <= 0 else int(current * 100 / total)
    filled = bar_width if total <= 0 else int(bar_width * current / total)
    return f"{prefix}[{'#' * filled}{'-' * (bar_width - filled)}] {percent}%", percent


def print_progress(current, total, prefix=""):
    """Оновлює ОДИН рядок консолі (перезаписує його, а не додає новий) -
    "лоудинг" з відсотками для довгих операцій (напр.
    checker_accounting.report_log_war_checker: зчитування десятків .docx ЖБД +
    сотень записів рапорту) - підтверджено користувачем: без цього незрозуміло,
    чи скрипт ще працює, чи "завис". Викликати з current == total НАПРИКІНЦІ
    циклу - друкує "100%" і завершує рядок переносом ("\\n"), щоб наступні
    print_green/print_yellow починались із чистого рядка, а не дописувались у
    той самий."""
    text, _percent = _bar_text(prefix, current, total)
    end = "\n" if current >= total else ""
    print(f"\r{text}", end=end, flush=True)


class ProgressBar:
    """Рядок "{prefix}[#####-------] 42%" на час довгої операції з кількох
    кроків різної тривалості (напр. генерація рапорту: таблиці пунктів, потім
    Word рахує сторінки) - підтверджено користувачем: інакше незрозуміло,
    скільки ще чекати. total і advance(amount) - у будь-яких одиницях
    (орієнтовно - секунди кроку), відсоток - частка виконаного.

        with ProgressBar("Рапорт: ", total=20) as progress:
            ...
            progress.advance(3)

    Поки рядок на екрані, print_red/print_yellow/print_green друкують над
    ним. Вихід з with - 100% і перенос рядка; виняток - рядок лише
    прибирається (трасування не дописується в смугу)."""

    def __init__(self, prefix, total):
        self.prefix = prefix
        self.total = total
        self.done = 0.0
        self._shown = ""
        self._percent = None

    def __enter__(self):
        global _active_bar
        _active_bar = self
        self.draw()
        return self

    def __exit__(self, exc_type, _exc, _tb):
        global _active_bar
        if exc_type is None:
            self.done = self.total
            self.draw()
            print(flush=True)
        else:
            self.clear()
        _active_bar = None
        return False

    def advance(self, amount=1):
        self.done = min(self.total, self.done + amount)
        _text, percent = _bar_text(self.prefix, self.done, self.total)
        if percent != self._percent:
            self.draw()

    def draw(self):
        text, self._percent = _bar_text(self.prefix, self.done, self.total)
        # Коротший рядок поверх довшого лишив би хвіст - добиваємо пробілами.
        print(f"\r{text.ljust(len(self._shown))}", end="", flush=True)
        self._shown = text

    def clear(self):
        if self._shown:
            print(f"\r{' ' * len(self._shown)}\r", end="", flush=True)
            self._shown = ""
