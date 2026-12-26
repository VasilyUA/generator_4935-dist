"""Запуск звірки витягів з ЖБД із ЖБД: python -m checker_log_war.compare_extracts <тека витягів>.

Запускається з "Порівняти з ЖБД.bat" у теці output/logwar (checker_log_war/launcher.py):
питає теку ЖБД (напр. resources/Листопад МП 2026), порівнює пункти 4, 5 і 6
витягів з ЖБД за ті самі дати й відкриває звіт Word. constants не імпортується
- місяць тут не потрібен.
"""
import os
import sys

from colorama import just_fix_windows_console
from InquirerPy.prompts.list import ListPrompt

from checker_log_war.comparison_report import report_path, write_report
from checker_log_war.comparison_rows import plural
from checker_log_war.extract_comparison import compare, log_war_folders, read_extracts
from utils.logging_utils import print_green, print_progress, print_yellow

PROJECT_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
RESOURCES_DIR = os.path.join(PROJECT_DIR, "resources")
DEFAULT_EXTRACTS_DIR = os.path.join(PROJECT_DIR, "output", "logwar")
_OTHER = "__other__"
_EXIT = "__exit__"


def _folder_choice(path, dates):
    count = len(dates)
    period = dates[0].strftime("%d.%m") if count == 1 else f"{dates[0].strftime('%d.%m')}-{dates[-1].strftime('%d.%m.%Y')}"
    return {"name": f"{os.path.basename(path)}  ({count} {plural(count, 'файл', 'файли', 'файлів')} ЖБД, {period})",
            "value": path}


def choose_log_war_folder(extract_dates, resources_dir=RESOURCES_DIR, ask=None, pick=None):
    """Тека ЖБД, обрана користувачем, або "" (вихід). Першою стоїть тека, де
    найбільше ЖБД за дати витягів. ask(choices) -> value, pick(title, start) -> тека
    - для тестів."""
    folders = log_war_folders(resources_dir)
    wanted = set(extract_dates)
    folders.sort(key=lambda item: -len(wanted & set(item[1])))
    if folders:
        choices = [_folder_choice(path, dates) for path, dates in folders]
        choices += [{"name": "Інша папка...", "value": _OTHER}, {"name": "Вихід", "value": _EXIT}]
        ask = ask or (lambda options: ListPrompt(message="Оберіть папку ЖБД:", choices=options,
                                                 default=options[0]["value"]).execute())
        answer = ask(choices)
    else:
        print_yellow(f"У {resources_dir} немає папок з файлами «ЖБД дд.мм.рррр.docx» - оберіть папку ЖБД у вікні.")
        answer = _OTHER
    if answer == _EXIT:
        return ""
    if answer == _OTHER:
        if pick is None:
            from utils.folder_picker import pick_folder
            pick = pick_folder
        answer = pick("Оберіть папку ЖБД", resources_dir if os.path.isdir(resources_dir) else None)
    return answer or ""


def resources_folder(extracts_dir, project_resources=RESOURCES_DIR):
    """resources програми, а немає її на цьому комп'ютері (checker_log_war/portable.py)
    чи в ній немає ЖБД - resources поруч з output, з якої витяги (папка етапу)."""
    nearby = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(extracts_dir))), "resources")
    if not log_war_folders(project_resources) and (log_war_folders(nearby) or not os.path.isdir(project_resources)):
        return nearby
    return project_resources


def run(extracts_dir, log_war_dir=None, open_report=True, ask=None, pick=None):
    """Порівнює витяги теки extracts_dir з ЖБД теки log_war_dir (None - спитати).
    Повертає шлях звіту або "" (немає що порівнювати чи користувач вийшов)."""
    extracts_dir = os.path.abspath(extracts_dir)
    if not os.path.isdir(extracts_dir):
        print_yellow(f"Немає папки з витягами: {extracts_dir}")
        return ""
    extracts = read_extracts(extracts_dir, warn=print_yellow)
    if not extracts:
        print_yellow(f"У папці {extracts_dir} немає витягів з ЖБД («Витяг з ЖБД для БР - ...docx»).")
        return ""

    if log_war_dir is None:
        log_war_dir = choose_log_war_folder([extract.date for extract in extracts], resources_folder(extracts_dir),
                                            ask=ask, pick=pick)
    if not log_war_dir:
        print_yellow("Папку ЖБД не обрано - порівняння не виконано.")
        return ""

    comparison = compare(extracts, log_war_dir, progress=lambda i, total: print_progress(i, total, "Порівнюю з ЖБД: "),
                         warn=print_yellow)
    path = report_path(extracts_dir, log_war_dir)
    write_report(comparison, path)

    to_fix = sum(1 for day in comparison.days if not day.same)
    if comparison.without_log_war:
        dates = ", ".join(date.strftime("%d.%m") for date, _extracts in comparison.without_log_war)
        print_yellow(f"Немає файлу ЖБД за {dates} - ці витяги не перевірено.")
    for day in comparison.days:
        if day.error:
            print_yellow(f"Не вдалось прочитати {os.path.basename(day.jbd_path)}: {day.error}")
    if to_fix:
        print_yellow(f"Текст витягів і ЖБД відрізняється в {to_fix} {plural(to_fix, 'файлі', 'файлах', 'файлах')} ЖБД - "
                     "що на що замінити, написано у звіті.")
    elif comparison.days:
        print_green("Розбіжностей немає.")
    print_green(f"Звіт: {path}")
    if open_report and hasattr(os, "startfile"):
        try:
            os.startfile(path)
        except OSError as error:
            print_yellow(f"Не вдалось відкрити звіт: {error}")
    return path


def main(argv=None):
    just_fix_windows_console()  # у старому вікні консолі замість кольорів були б їх коди
    args = sys.argv[1:] if argv is None else argv
    extracts_dir = args[0] if args else DEFAULT_EXTRACTS_DIR
    try:
        run(extracts_dir)
    except KeyboardInterrupt:
        print_yellow("Перервано.")


if __name__ == "__main__":
    main()
