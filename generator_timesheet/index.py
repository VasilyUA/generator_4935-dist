import os
import sys
import warnings
from collections import Counter
from datetime import date, datetime, timedelta

from InquirerPy.prompts.list import ListPrompt

from utils.project_settings import stop_on_invalid_settings
from utils.settings_book import SETTINGS_FILE_NAME

# constants.py перевіряє книгу налаштувань під час імпорту: помилка в ній -
# червоне пояснення, що виправити, а не трасування Python.
with stop_on_invalid_settings(os.path.join(os.path.dirname(os.path.abspath(__file__)), "resources", SETTINGS_FILE_NAME)):
    import constants  # noqa: F401

from constants import (
    ADDON_BOOK_KINDS,
    ADDON_IMPLAUSIBLE_FUTURE_DAYS,
    ADDONS_DIR,
    INFORMATION_UNIT_DIR,
    INFORMATION_UNIT_KEEP_FILE_NAME,
    MEMORY_BOOK_FILE_NAME,
    MISMATCH_REPORT_FILE_NAME,
    OCR_CACHE_DAYS,
    OCR_CACHE_DIR,
    OUTPUT_DIR,
    PERSONEL_LIST_FILE_NAME,
    REPORT_DIR,
    REPORT_UNIT_DIR,
    REPORTS_SIGNAL_GROUP_NAME,
    RESOURCES_DIR,
    SCHEDULE_UNIT_DIR,
)
from content.addon_mismatch_checker import is_warning_only, only_names_differ
from content.bchs_subdivisions import file_subdivision, missing_subdivisions
from content.daily_report_reader import report_dates
from content.ignore_marks import read_marks, sheet_counts
from content.information_unit_reader import read_information_unit_snapshot
from content.mismatch_workbook import (
    ADDON_WARNINGS_SHEET_TITLE,
    PAYMENT_RULES_SHEET_TITLE,
    PAYMENTS_REVIEW_SHEET_TITLE,
    REVIEW_SHEET_TITLE,
    UNIT_REPORTS_SHEET_TITLE,
    UNIT_SCHEDULES_SHEET_TITLE,
)
from content.ocr_engine import prune_cache
from content.program_memory import load_memory, save_memory
from content.signal_bchs import SignalFetchError, fetch_bchs_files
from content.signal_reports import sync_reports_and_schedules
from content.signal_unit_files import fetch_unit_documents
from content.status_names import to_display
from content.unit_check_sheet import people_count
from content.unit_documents import REPORT_KIND, SCHEDULE_KIND, roster_people, snapshot_people
from content.unit_report_checker import check_unit_reports, write_unit_reports_sheet
from content.unit_schedule_checker import check_unit_schedules, write_unit_schedules_sheet
from generators.check_addon_mismatches import addon_files, check_addon_mismatches_file
from generators.generate_payments_timesheet import check_minimum_on_30_file, generate_payments_timesheet
from generators.generate_rop_vop_statement import generate_rop_vop_statement
from generators.generate_timesheet import generate_timesheet
from generators.new_month import (
    archived_month,
    closed_month_timesheet,
    days_without_report,
    leaving_people,
    month_text,
    oblik_days,
    prepare_new_month,
)
from utils import project_settings, run_report
from utils.backup import backup_resources_and_output
from utils.folder_picker import pick_folder
from utils.logging_utils import (
    PURPLE,
    print_blue,
    print_cyan,
    print_green,
    print_grey,
    print_heading,
    print_plain,
    print_purple,
    print_red,
    print_report,
    print_rows,
    print_step,
    print_yellow,
)
from utils.output_folder import clear_information_unit_directory, clear_output_directory, open_file, open_folder
from utils.progress_line import ProgressLine
from utils.prompts import ask_checked, ask_recent_date, ask_yes_no

# Реальні resources/ОБЛІК.xlsx і файли information_unit мають розширення
# Excel, яких openpyxl не розбирає (умовне форматування й перевірка даних
# "extLst", малюнки), і він попереджає про це при кожному читанні. На
# результат це не впливає - проєкт читає лише значення клітинок і пише власні
# кольори, - тож ховаємо саме ці повідомлення, а не всі попередження.
for _message in (
    r"Conditional Formatting extension is not supported.*",
    r"Data Validation extension is not supported.*",
    r"DrawingML support is incomplete.*",
):
    warnings.filterwarnings("ignore", message=_message, category=UserWarning)

GENERATE_ALL = "generate_all"
STOP_SCRIPT = "stop_script"

# Лише два пункти (рішення користувача 25.12.2026): генерація одразу робить
# усі файли й перевірки (які саме - галочками, _ask_steps), тож окремих пунктів
# для них немає.
_GENERATE_CHOICES = [
    {"name": "Розпочати генерацію з перевіркою", "value": GENERATE_ALL},
    {"name": "Зупинити скрипт", "value": STOP_SCRIPT},
]

# "Розпочати генерацію з перевіркою" кладе всі результати в одну теку. Обидва ОБЛІК за
# замовчуванням називаються "ОБЛІК.xlsx", тож стройовий отримує власну
# назву, а Відомість - фіксовану замість "підрозділ + місяць" (так попросив
# користувач).
_ALL_PERSONEL_LIST_OUTPUT_FILE_NAME = os.path.join(OUTPUT_DIR, "ОБЛІК по стройовій.xlsx")
_ALL_ROP_VOP_STATEMENT_OUTPUT_FILE_NAME = os.path.join(OUTPUT_DIR, "Відомість 170_70.xlsx")

# Усе, що скрипт може зробити за запуск, - одним списком з галочками (рішення
# користувача 28.12.2026; колись - 10-14 окремих питань, частина посеред
# роботи). Позначене пам'ятається до наступного разу (content/program_memory.py).
FETCH_REPORTS = "fetch_reports"
FETCH_BCHS = "fetch_bchs"
FETCH_UNIT_DOCUMENTS = "fetch_unit_documents"
CHECK_ADDONS = "check_addons"
CHECK_PAYMENT_RULES = "check_payment_rules"
CHECK_UNIT_REPORTS = "check_unit_reports"
CHECK_UNIT_SCHEDULES = "check_unit_schedules"
SHOW_OUTSIDERS = "show_outsiders"
# Книги addons - окремою галочкою кожна: користувач сам обирає, чиї
# розбіжності показати (прохання 28.12.2026). Галочка - за типом книги, а не за
# назвою файлу: нова версія книги з іншою назвою лишається позначеною.
_BOOK_STEPS = {f"{CHECK_ADDONS}:{kind}": kind for kind in ADDON_BOOK_KINDS}
_STEP_GROUPS = (
    ("Отримати з Signal:", (
        (FETCH_REPORTS, "рапорти батальйону й відомості ВОП-РОП"),
        (FETCH_BCHS, "файли БЧС"),
        (FETCH_UNIT_DOCUMENTS, "рапорти й відомості підрозділів"),
    )),
    ("Звірити ОБЛІК з книгами addons:", tuple((step, ADDON_BOOK_KINDS[kind]) for step, kind in _BOOK_STEPS.items())),
    ("Перевірити за книгами addons:", ((CHECK_PAYMENT_RULES, PAYMENT_RULES_SHEET_TITLE),)),
    ("Звірити за обрану дату:", (
        (CHECK_UNIT_REPORTS, "рапорти підрозділів"),
        (CHECK_UNIT_SCHEDULES, "відомості підрозділів"),
        (SHOW_OUTSIDERS, "показати й людей з відомостей, яких немає ні в ОБЛІК, ні в БЧС"),
    )),
)
# Без книг resources/addons цих галочок не пропонують.
_NEED_ADDONS = (*_BOOK_STEPS, CHECK_PAYMENT_RULES)
# Стоять, доки користувач сам не зніме (решти вперше немає): перевірка виплат і
# до галочки робилась щоразу. Пам'ятається саме зняття - _UNTICKED + значення.
_ON_BY_DEFAULT = (CHECK_PAYMENT_RULES,)
_UNTICKED = "off:"

# Єдине питання наприкінці.
OPEN_REPORT = "open_report"
APPLY_IGNORE = "apply_ignore"
OPEN_OUTPUT = "open_output"
SAVE_COPY = "save_copy"
OPEN_NOTHING = "open_nothing"

# Замість галочок книг addons, коли тека addons порожня.
_NO_ADDONS_NOTE = "Немає книг в resources\\addons додайте папку з книгами для додаткової перевірки."
# Перше питання скрипта: дата не лише для завантаження файлів, а й кінець
# перевірок ОБЛІК - "на 30" і звірки з addons (рішення користувача 08.12.2026).
_DATE_QUESTION = "Оберіть дату, по яку включно отримати файли й перевірити ОБЛІК (БЧС - за цю дату)"


def _period_text(check):
    """"З 01.12.2026 по 08.12.2026" - період правила "на 30" (MinimumOn30Check)."""
    if check.first_day is None:
        return "За період"
    return f"З {check.first_day:%d.%m.%Y} по {check.last_day:%d.%m.%Y}"


def _check_minimum_on_30_in(file_path, until=None):
    """Правило "мінімум людей підрозділу на 30" для файлу ОБЛІК для виплат
    (рішення користувача): скільки людей на 30 з 1-го числа місяця до until
    (дата, обрана на старті; None - увесь місяць), скільки їх за планом (сума
    "Мінімум на 30", питання користувача 28.12.2026) і кожен підрозділ, "6 з 7",
    - і де бракує, і де досить чи понад мінімум (прохання користувача
    31.12.2026). Лише друк, без питань: решта кроків
    "Розпочати генерацію з перевіркою" не зупиняється."""
    print_heading("Люди на 30")
    try:
        check = check_minimum_on_30_file(file_path, until=until)
    except (PermissionError, ValueError) as e:
        print_red(str(e))
        return
    counted = f"{_period_text(check)}: {people_count(check.people_count)}"
    if not check.has_minimums:
        print_green(f"{counted}.")
        print_grey("Мінімум не перевірено: його не задано для жодного підрозділу",
                   f'resources/{SETTINGS_FILE_NAME}, аркуш "Загальні", таблиця "Підрозділи", колонка "Мінімум на 30"')
        run_report.add(run_report.DONE, f"На 30 - {counted[:1].lower()}{counted[1:]} (мінімум не задано)", order=4)
        return
    counted += f", за планом {check.planned}."
    rows = [(row["subdivision"], f"{row['count']} з {row['minimum']}" if row["minimum"] is not None
             else f"{row['count']} (мінімум не задано)") for row in check.subdivisions]
    lines = [f"{name} - {value}" for name, value in rows]
    if not check.shortfalls:
        print_green(f"{counted} У кожному підрозділі не менше, ніж треба.")
        print_rows(rows)
        run_report.add(run_report.DONE, f"На 30 - {counted[:1].lower()}{counted[1:]} У кожному підрозділі досить.",
                       lines=lines, order=4)
        return
    print_green(counted)
    print_yellow(f"Бракує людей у підрозділах: {len(check.shortfalls)}")
    print_rows(rows)
    run_report.add(run_report.THEIRS, f"Бракує людей на 30 у підрозділах: {len(check.shortfalls)} "
                                     f"({counted[:1].lower()}{counted[1:-1]})", lines=lines, order=5)


def _print_unrecognized_addons(paths):
    kinds = ", ".join(f"ні {name}" for name in ADDON_BOOK_KINDS.values())
    for path in paths:
        print_yellow(f"Книгу не розпізнано ({kinds}) - пропущено: {os.path.basename(path)}")
        run_report.add(run_report.YOURS, f"Книгу не розпізнано й пропущено: {os.path.basename(path)} - замініть чи "
                                         f"приберіть з {ADDONS_DIR}", order=5)


def _print_missing_books(names):
    """Книги якогось типу немає в addons - це не помилка: звірено решту."""
    if names:
        text = f"У {ADDONS_DIR} немає: {', '.join(names)} - звірено без них."
        print_blue(text)
        run_report.add(run_report.WAITING, text, order=2)


def _print_implausible_dates(records, book_names):
    """Записи addons з датою, надто далекою в майбутньому
    (ADDON_IMPLAUSIBLE_FUTURE_DAYS), чи з кінцем раніше за початок - найпевніше,
    помилка в році. Розбіжності через них хибні, а виправляти треба саму книгу,
    тож друкуємо книгу (book_names - AddonCheckResult.book_names), аркуш і ПІБ."""
    if not records:
        return
    print_cyan(f"Помилкові дати в книгах: {len(records)} (кінець раніше за початок або пізніше за сьогодні більш ніж на "
               f"{ADDON_IMPLAUSIBLE_FUTURE_DAYS} дн.). Розбіжності через них хибні - виправте в книзі:")
    lines = []
    for record in records:
        end = f"{record['end_date']:%d.%m.%Y}" if record.get("end_date") else "не вказано"
        lines.append(f"{book_names.get(record['source_file'], record['source_file'])}, аркуш «{record['source_sheet']}»: "
                     f"{record['pib_raw']}, {record['start_date']:%d.%m.%Y}-{end}")
        print_plain(f"    {lines[-1]}")
    run_report.add(run_report.THEIRS, f"Помилкові дати в книгах: {len(records)}", lines=lines, order=3)


def _checked_days_text(checked_days):
    """" - дні з 30.11.2026 по 08.12.2026" (AddonCheckResult.checked_days)."""
    if not checked_days:
        return " - жодного дня Табеля до обраної дати"
    first_day, last_day = checked_days
    return f" - дні з {first_day:%d.%m.%Y} по {last_day:%d.%m.%Y}"


def _check_addon_mismatches_in(oblik_path, until=None, kinds=None):
    """Звіряє аркуш "Табель" файлу oblik_path з книгами resources/addons (тип
    кожної розпізнається за вмістом; kinds - позначені галочками, None - усі) і
    друкує результат. until - дата, обрана на старті: звіряються дні Табеля з
    першої колонки-дати (останній день попереднього місяця) по неї включно
    (рішення користувача)."""
    print_heading("Звірка з книгами addons")
    try:
        result = check_addon_mismatches_file(oblik_path, report_dir=REPORT_DIR, until=until, kinds=kinds)
    except (PermissionError, ValueError) as e:
        print_red(str(e))
        return

    def book_name(source_file):
        return result.book_names.get(source_file, source_file)

    _print_unrecognized_addons(result.unrecognized_files)
    if result.checked_files:
        checked = "Звірено: " + ", ".join(book_name(os.path.splitext(os.path.basename(path))[0])
                                          for path in result.checked_files) + _checked_days_text(result.checked_days)
        print_green(checked + ".")
        run_report.add(run_report.DONE, f"{checked} (книги addons).", order=4)
    if result.unticked_books:
        unticked = ", ".join(result.unticked_books)
        print_grey(f"Без галочки, тож розбіжностей не показано: {unticked}.")
        run_report.add(run_report.WAITING, f"Книги addons без галочки не звірялись: {unticked}", order=3)
    for name, saved in result.stale_books:
        run_report.add(run_report.WAITING, f"Свіжа книга «{name}»: збережена {saved:%d.%m.%Y}, а розбіжності є й "
                                           "за пізніші дні", order=1)
    _print_missing_books(result.missing_books)
    if not result.checked_files:
        return
    _print_implausible_dates(result.implausible_date_records, result.book_names)
    if result.report_path is None:
        print_green("Розбіжностей з addons не знайдено.")
        return

    # Записи лише з попередженням (відпустка без "Куди вибув", без БЗВП на
    # 30/70/100/170, статуси збігаються) - окремим рядком. Різниця лише в
    # написанні ПІБ - не розбіжність періоду, а окрема таблиця звіту.
    warning_records = [record for record in result.period_mismatches if is_warning_only(record)]
    error_records = [record for record in result.period_mismatches
                     if not is_warning_only(record) and not only_names_differ(record)]
    misspelled_records = [record for record in result.period_mismatches if record.get("misspelled")]
    if error_records:
        print_yellow(f"Статуси не збігаються, записів: {len(error_records)}",
                     f"{result.report_path}, окремий аркуш на кожну книгу")
        print_rows(Counter(book_name(record["source_file"]) for record in error_records).most_common())
    if result.unmapped_people:
        print_yellow(f"Незрозумілий статус на Алф2 (book61): {people_count(len(result.unmapped_people))}",
                     f"{result.report_path}, аркуш «{ADDON_WARNINGS_SHEET_TITLE}»")
    if result.rank_mismatches:
        print_yellow(f"Звання в ОБЛІК не таке, як на Алф1 (book61): {people_count(len(result.rank_mismatches))}",
                     f'{result.report_path}, таблиця "Невідповідності звання"')
    if result.position_mismatches:
        print_yellow(f"Посада в ОБЛІК не така, як на Алф1 (book61): {people_count(len(result.position_mismatches))}",
                     f'{result.report_path}, таблиця "Невідповідності посади"')
    if misspelled_records:
        print_cyan(f"ПІБ у книзі написано інакше: {people_count(len(misspelled_records))}",
                   f'{result.report_path}, таблиця "Невідповідності ПІБ"')
    if warning_records:
        print_cyan("У book61 відпустка без \"Куди вибув\" чи людина без БЗВП на 30/70/100/170: "
                   f"{people_count(len(warning_records))}", f"{result.report_path}, блакитним")


def _dates_text(days):
    return ", ".join(day.strftime("%d.%m") for day in days)


def _note_reports_after(fetch_date):
    """Рапорти resources/report, пізніші за дату, обрану на старті (лишились з
    попереднього запуску), генерація не читає (рішення користувача - одна дата
    на все) - рядок довідки, щоб порожні дні табеля після неї не дивували."""
    later = sorted({day for day in report_dates(REPORT_DIR) if day > fetch_date})
    if later:
        print_grey(f"Рапорти за {_dates_text(later)} пізніші за обрану дату {fetch_date:%d.%m.%Y} - не враховано.")


def _prepare_new_month(first_day, last_day):
    """ОБЛІК на місяць після last_day (остання дата наявного;
    generators/new_month.py). Повертає, чи підготовлено: без рапорту за
    last_day статусів на кінець місяця немає, тож нічого не змінюється."""
    if days_without_report(first_day, last_day):
        _sync_reports_from_signal(last_day)
    missing = days_without_report(first_day, last_day)
    if last_day in missing:
        print_yellow(f"Рапорту за {last_day:%d.%m.%Y} ще немає - без нього не видно статусів на кінець місяця. Новий "
                     "місяць не підготовлено, нічого не змінено. З'явиться рапорт - запустіть скрипт ще раз.")
        return False
    if missing:
        print_yellow(f"Немає рапортів за {_dates_text(missing)}: змін за ці дні в новому ОБЛІК не буде.")
    try:
        # "Ігнорувати", обране в останньому mis_match.xlsx, - поки його не архівовано.
        if not _apply_ignore_marks():
            return False
        timesheet = closed_month_timesheet(last_day)
        leaving = leaving_people(timesheet)
        removed = ask_checked(
            f"Кого не переносити в {month_text(last_day + timedelta(days=1))}?",
            [(f"{person.pib} - {to_display(person.status)}", person.pib, person.is_gone) for person in leaving],
        ) if leaving else []
        result = prepare_new_month(timesheet, removed)
    except (OSError, ValueError) as e:
        print_red(str(e))
        return False
    print_green(f"ОБЛІК на {month_text(last_day + timedelta(days=1))} готовий: {PERSONEL_LIST_FILE_NAME}, "
                f"{people_count(result.people)}, статуси - на {last_day:%d.%m.%Y}.")
    if result.removed:
        print_yellow(f"Не перенесено ({len(result.removed)}): {', '.join(result.removed)}.")
    print_green(f"{month_text(last_day).capitalize()} збережено: {result.archive_dir}")
    print_yellow(f"Файли БЧС у {INFORMATION_UNIT_DIR} ще за {month_text(last_day)}: отримайте свіжі, а в "
                 f"{INFORMATION_UNIT_KEEP_FILE_NAME} поставте дати нового місяця.")
    if result.locked_files:
        print_yellow("Старі файли, яких не вдалося прибрати з робочих тек (найпевніше, відкриті), - закрийте й "
                     "видаліть їх самі: " + ", ".join(os.path.basename(path) for path in result.locked_files) + ".")
    return True


def _offer_new_month(fetch_date):
    """Дата пізніша за останню колонку ОБЛІК - пропозиція підготувати його на
    наступний місяць (прохання користувача 28.12.2026). Дата раніша за нього
    (місяць уже закрито) - підказка, де той місяць, і кінець: генерувати нема
    з чого. Повертає, чи можна йти далі."""
    days = oblik_days()
    while days is not None and fetch_date > days[1]:
        new_month = month_text(days[1] + timedelta(days=1))
        if not ask_yes_no(f"ОБЛІК.xlsx - за {month_text(days[1])}. Підготувати його на {new_month}?", default=True):
            return True
        if not _prepare_new_month(*days):
            return True
        days = oblik_days()
    archive_dir = archived_month(fetch_date) if days is not None and fetch_date <= days[0] else None
    if archive_dir:
        print_yellow(f"ОБЛІК.xlsx уже за {month_text(days[1])}, а {month_text(fetch_date)} закрито: його файли - "
                     f"{archive_dir}. Оберіть пізнішу дату.")
        return False
    return True


def _missing_files_message(result):
    """Одне повідомлення на всі відсутні файли одного виду (рішення
    користувача): заголовок з назвою групи Signal і рядок на кожен день -
    "файлу за ДЕНЬ - назва". У відомості ВОП-РОП дата в назві на день пізніша
    за ДЕНЬ (content/signal_reports.py::_SCHEDULE_DAY_OFFSET). Назва групи - з
    НАЛАШТУВАННЯ.xlsx, з великої літери."""
    group = REPORTS_SIGNAL_GROUP_NAME[:1].upper() + REPORTS_SIGNAL_GROUP_NAME[1:]
    lines = [f" - файлу за {day:%d.%m.%Y} - {file_name} (ні в Signal, ні в теці)" for day, file_name in result.missing]
    return f"В Signal у групі {group}, {result.absent_label} немає:\n" + "\n".join(lines) + "."


def _sync_reports_from_signal(last_date):
    """Звіряє рапорти й відомості ВОП-РОП з групою Signal за дні до last_date
    (дата, обрана на старті) включно: нові довантажуються, застарілі
    замінюються найновішими. Якщо Signal недоступний - червоне повідомлення, і
    скрипт іде далі."""
    try:
        results = sync_reports_and_schedules(today=last_date)
    except SignalFetchError as e:
        print_red(str(e))
        return
    for result in results:
        parts = [f"нових {len(result.new)}" + (f" ({_dates_text(result.new)})" if result.new else ""),
                 f"оновлено {len(result.updated)}" + (f" ({_dates_text(result.updated)})" if result.updated else ""),
                 f"актуальних {len(result.actual)}"]
        text = f"Signal, {result.label}: " + ", ".join(parts) + "."
        print_green(text)
        if result.new or result.updated:
            run_report.add(run_report.DONE, text, order=5)
        for file_name in result.failed:
            print_red(f"Signal, {result.label}: не вдалося завантажити {file_name}.")
        if result.missing:
            print_blue(_missing_files_message(result))
            run_report.add(run_report.THEIRS, f"Ще не надіслали в групу «{REPORTS_SIGNAL_GROUP_NAME}» "
                                              f"{result.absent_label}",
                           lines=[f"за {day:%d.%m.%Y} - {file_name}" for day, file_name in result.missing], order=4)


def _fetch_bchs_files(bchs_date):
    """Очищає INFORMATION_UNIT_DIR (крім INFORMATION_UNIT_KEEP_FILE_NAME) і
    завантажує туди файли БЧС за bchs_date (дата, обрана на старті) з групи
    Signal; від підрозділу, який за цю дату ще не надіслав, - його попередній.
    Очікувані збої (Signal не встановлено, групу не знайдено) друкуються
    червоним, а чого в групі ще немає - синім, і скрипт іде далі зі старою чи
    порожньою текою."""
    date_text = bchs_date.strftime("%d.%m.%Y")
    clear_information_unit_directory(INFORMATION_UNIT_DIR, INFORMATION_UNIT_KEEP_FILE_NAME)
    earlier = {}
    try:
        fetched = fetch_bchs_files(bchs_date, INFORMATION_UNIT_DIR, earlier=earlier)
    except SignalFetchError as e:
        print_red(str(e))
        return
    if not fetched:
        text = f"Файлів БЧС за {date_text} у групі Signal ще немає."
        print_blue(text)
        run_report.add(run_report.THEIRS, f"Ще не надіслали жодного файлу БЧС за {date_text}", order=4)
        return
    today = [name for name in fetched if name not in earlier]
    if earlier:
        text = f"Завантажено файлів БЧС: {len(fetched)}, з них за {date_text}: {len(today)}."
    else:
        text = f"Завантажено файлів БЧС за {date_text}: {len(fetched)}."
    print_green(text)
    run_report.add(run_report.DONE, text, order=5)
    missing = missing_subdivisions(today)
    _print_waiting("файлів БЧС", missing, _earlier_text(earlier, missing))


def _earlier_text(earlier, subdivisions):
    """"Поки взято попередні: за 28.12 - АЛЬФА, БРАВО; за 27.12 - ЧАРЛІ." - з
    чиїх файлів і за який день узято дані subdivisions; "" - таких немає."""
    days = {file_subdivision(name): day for name, day in earlier.items()}
    by_day = {}
    for subdivision in subdivisions:
        if subdivision in days:
            by_day.setdefault(days[subdivision], []).append(subdivision.upper())
    if not by_day:
        return ""
    parts = "; ".join(f"за {day:%d.%m} - {', '.join(names)}" for day, names in sorted(by_day.items(), reverse=True))
    return f"Поки взято попередні: {parts}."


def _print_waiting(what, subdivisions, note=""):
    """Підрозділи, від яких ще немає файлу, - одним рядком (10 окремих рядків
    ховали решту повідомлень, прохання користувача 28.12.2026). note - що
    взято замість них."""
    if subdivisions:
        names = ", ".join(name.upper() for name in subdivisions)
        print_blue(f"Ще немає {what} ({len(subdivisions)}): {names}." + (f" {note}" if note else ""))
        run_report.add(run_report.THEIRS, f"Ще не надіслали {what} ({len(subdivisions)}): {names}",
                       lines=[note] if note else (), order=4)


def _unit_ocr_cache():
    """Тека постійного кешу розпізнавання (constants.OCR_CACHE_DIR) - уже без
    записів, старших за OCR_CACHE_DAYS днів."""
    prune_cache(OCR_CACHE_DIR, OCR_CACHE_DAYS)
    return OCR_CACHE_DIR


def _sent_later_text(late):
    """Хто надіслав документ пізніше за його день (UnitFilesResult.late):
    " Надіслано пізніше: ПІДРОЗДІЛ - 25.12." - реальний випадок: рапорт за
    24.12 прийшов 25.12."""
    senders = [f"{unit.upper() if unit else name} - {day:%d.%m}" for unit, name, day in late or []]
    return f" Надіслано пізніше: {', '.join(senders)}." if senders else ""


def _fetch_unit_documents(day):
    """Рапорти й відомості РОП-ВОП підрозділів за day (дата, обрана на старті)
    з групи Signal, тієї самої, що й файли БЧС, - у REPORT_UNIT_DIR/ДД.ММ.РРРР і
    SCHEDULE_UNIT_DIR/ДД.ММ.РРРР. Рапорт подають усі підрозділи: скільки
    підрозділів з усіх його надали (і хто надіслав пізніше за day), а нижче -
    від кого рапорту ще немає (_print_waiting). Про відомості -
    лише скільки завантажено: немає відомості - отже, ніхто з підрозділу не
    на РОП/ВОП/ТОТ/ТМП, це не помилка. Червоним - лише збої: Signal недоступний
    (скрипт іде далі), файл не завантажився."""
    date_text = day.strftime("%d.%m.%Y")
    try:
        with ProgressLine("Рапорти й відомості з Signal") as line:
            result = fetch_unit_documents(day, REPORT_UNIT_DIR, SCHEDULE_UNIT_DIR, progress=line.show,
                                          cache_dir=_unit_ocr_cache())
    except SignalFetchError as e:
        print_red(str(e))
        return
    reports = result.saved.get(REPORT_KIND, [])
    units = {unit for unit, _name in reports if unit}
    unknown = [name for unit, name in reports if not unit]
    if reports:
        text = f"Завантажено рапортів підрозділів за {date_text}: {len(units)} з {len(units) + len(result.missing)}."
        if unknown:
            text += f" Ще {len(unknown)} - підрозділ не визначено: {', '.join(unknown)}."
        print_green(text + _sent_later_text(result.late.get(REPORT_KIND)))
        run_report.add(run_report.DONE, text, order=5)
        _print_waiting("рапортів підрозділів", result.missing)
    else:
        print_blue(f"Рапортів підрозділів за {date_text} у групі Signal ще немає.")
        run_report.add(run_report.THEIRS, f"Ще не надіслали жодного рапорту підрозділів за {date_text}", order=4)
    schedules = result.saved.get(SCHEDULE_KIND, [])
    if schedules:
        text = f"Завантажено відомостей підрозділів за {date_text}: {len(schedules)}."
        print_green(text + _sent_later_text(result.late.get(SCHEDULE_KIND)))
        run_report.add(run_report.DONE, text, order=5)
    for name, reason in result.unclassified:
        text = f"Signal: {name} - не вдалося визначити, рапорт це чи відомість ({reason}), - не збережено."
        print_yellow(text)
        run_report.add(run_report.YOURS, text, order=4)
    for name in result.failed:
        print_red(f"Signal: не вдалося завантажити {name}.")


def _check_unit_reports(day, roster, bchs_people):
    """Рапорти підрозділів за day проти рапорту батальйону, лише зміни за цю
    дату (content/unit_report_checker.py): друк і аркуш "Рапорти підрозділів"
    з текстом командирам унизу (лише з розбіжностями). Обидві звірки
    підрозділів друкують фіолетовим (print_purple, рішення користувача
    25.12.2026); червоне - коли файл не вдалося записати. Повертає шлях
    mis_match.xlsx, якщо аркуш записано."""
    with ProgressLine("Звіряю рапорти підрозділів", color=PURPLE) as line:
        check = check_unit_reports(day, REPORT_UNIT_DIR, REPORT_DIR, roster, extra_people=bchs_people,
                                   cache_dir=_unit_ocr_cache(), progress=line.show,
                                   ignore=constants.UNIT_REPORTS_IGNORE_LIST)
    if check.error:
        print_purple(check.error)
        run_report.add(run_report.WAITING, f"Рапорти підрозділів не звірено: {check.error}", order=2, color=PURPLE)
        return None
    read = sum(1 for report in check.reports if report.is_read)
    print_purple(f"Рапорти підрозділів за {day:%d.%m.%Y}: прочитано {read} з {len(check.reports)}.")
    for item in check.unread:
        print_purple(f"Рапорт {item['file']} не перевірено: {item['reason']}.")
    run_report.add(run_report.DONE, f"Рапорти підрозділів за {day:%d.%m.%Y}: прочитано {read} з {len(check.reports)}, "
                                    f"розбіжностей {len(check.mismatches)}.", order=4, color=PURPLE)
    _ask_to_look("Не перевірено рапортів", check.unread)
    try:
        path = write_unit_reports_sheet(check, MISMATCH_REPORT_FILE_NAME)
    except PermissionError as e:
        print_red(str(e))
        return None
    if check.mismatches:
        print_purple(f"Розбіжностей рапортів підрозділів з рапортом батальйону за {day:%d.%m.%Y}: "
                     f"{len(check.mismatches)}", f"{path}, аркуш «{UNIT_REPORTS_SHEET_TITLE}»")
    else:
        print_purple(f"Розбіжностей рапортів підрозділів з рапортом батальйону за {day:%d.%m.%Y} не знайдено.")
        # Аркуша немає, тож і тексту про них немає.
        _print_waiting("рапортів підрозділів", check.missing_units)
    _print_manual_rows("Рядків скану рапортів для ручної перевірки", check.manual, path, UNIT_REPORTS_SHEET_TITLE)
    return path


def _ask_to_look(title, unread):
    """Документи, які скрипт не зміг прочитати, - пунктом підсумку."""
    if unread:
        run_report.add(run_report.YOURS, f"{title}: {len(unread)} - перегляньте самі",
                       lines=[f"{item['file']}: {item['reason']}" for item in unread], order=4, color=PURPLE)


def _print_manual_rows(title, manual, sheet_path, sheet_title):
    """Рядки скану, де людину чи позначку не впізнано: є аркуш - лише скільки
    їх і де; аркуша немає (розбіжностей немає, рішення користувача
    18.12.2026) - самі рядки, щоб вони не губились."""
    if not manual:
        return
    if sheet_path:
        where = f"{sheet_path}, аркуш «{sheet_title}»"
        print_purple(f"{title}: {len(manual)}", where)
        run_report.add(run_report.YOURS, f"{title}: {len(manual)}", where, order=4, color=PURPLE)
        return
    print_purple(f"{title}: {len(manual)}:")
    for item in manual:
        print_purple(f"  {item['file']}: {item['text']}")
    run_report.add(run_report.YOURS, f"{title}: {len(manual)}",
                   lines=[f"{item['file']}: {item['text']}" for item in manual], order=4, color=PURPLE)


def _check_unit_schedules(day, roster, snapshot, show_outsiders=False):
    """Відомості РОП-ВОП підрозділів за day проти ТАБЕЛЬ файлів БЧС, лише цей
    день (content/unit_schedule_checker.py): аркуш "Відомості підрозділів" з
    текстом командирам унизу (лише з розбіжностями). У консолі (фіолетовим, як
    і рапорти) - лише скільки прочитано, незвірені файли й рядки скану для
    ручної перевірки; розбіжності видно на аркуші (прохання користувача
    15.12.2026). show_outsiders - чи показувати (на аркуші й у тексті під ним)
    людей, яких немає ні в ОБЛІК, ні в
    БЧС (галочка SHOW_OUTSIDERS): їх буває багато, напр. уся рота, якої ще
    немає в ОБЛІК; без галочки - лише скільки їх (18.12.2026). Немає
    відомостей - нічого не друкується: ніхто не на РОП/ВОП/ТОТ/ТМП. Повертає
    шлях mis_match.xlsx, якщо аркуш записано."""
    with ProgressLine("Звіряю відомості підрозділів", color=PURPLE) as line:
        check = check_unit_schedules(day, SCHEDULE_UNIT_DIR, INFORMATION_UNIT_DIR, roster, snapshot=snapshot,
                                     cache_dir=_unit_ocr_cache(), progress=line.show,
                                     ignore=constants.UNIT_SCHEDULES_IGNORE_LIST)
    if check.error:
        if not check.no_files:
            print_purple(check.error)
            run_report.add(run_report.WAITING, f"Відомості підрозділів не звірено: {check.error}", order=2,
                           color=PURPLE)
        return None
    read = sum(1 for schedule in check.schedules if schedule.is_read)
    print_purple(f"Відомості підрозділів за {day:%d.%m.%Y}: прочитано {read} з {len(check.schedules)}.")
    for item in check.unread:
        print_purple(f"Відомість {item['file']} не перевірено: {item['reason']}.")
    run_report.add(run_report.DONE, f"Відомості підрозділів за {day:%d.%m.%Y}: прочитано {read} з "
                                    f"{len(check.schedules)}, розбіжностей {len(check.rows)}.", order=4, color=PURPLE)
    _ask_to_look("Не перевірено відомостей", check.unread)
    if check.outsiders and not show_outsiders:
        print_purple(f"Людей з відомостей, яких немає ні в ОБЛІК, ні в БЧС: {len(check.outsiders)} - не показано "
                     "(щоб побачити, поставте галочку на початку).")
    try:
        path = write_unit_schedules_sheet(check, MISMATCH_REPORT_FILE_NAME, show_outsiders=show_outsiders)
    except PermissionError as e:
        print_red(str(e))
        return None
    _print_manual_rows("Рядків скану відомостей для ручної перевірки", check.manual, path, UNIT_SCHEDULES_SHEET_TITLE)
    return path


def _check_unit_documents(day, reports, schedules, show_outsiders=False):
    """Обрані звірки підрозділів за day: reports - рапорти, schedules -
    відомості (галочки CHECK_UNIT_REPORTS і CHECK_UNIT_SCHEDULES, рішення
    користувача 27.12.2026)."""
    if not reports and not schedules:
        return
    print_heading("Рапорти й відомості підрозділів")
    roster = roster_people()
    snapshot, _skipped = read_information_unit_snapshot(INFORMATION_UNIT_DIR)
    if reports:
        _check_unit_reports(day, roster, snapshot_people(snapshot))
    if schedules:
        _check_unit_schedules(day, roster, snapshot, show_outsiders)


def _report_mis_match():
    """mis_match.xlsx - єдине місце розбіжностей: у підсумку - по рядку на
    аркуш, а тексти тим, хто веде книги, чи командирам - під таблицями. Файлу
    немає - усе, що звірялось, б'ється."""
    counts = sheet_counts(MISMATCH_REPORT_FILE_NAME)
    if not counts:
        text = "mis_match.xlsx немає: усе, що звірялось, б'ється."
        if run_report.has(run_report.FAILED, run_report.WAITING):
            text = "mis_match.xlsx немає, але звірено не все (див. нижче)."
        run_report.add(run_report.DONE, text, order=0)
        return
    lines = []
    for count in counts:
        if count.title in (REVIEW_SHEET_TITLE, PAYMENTS_REVIEW_SHEET_TITLE) or (count.rows and not count.people):
            lines.append(f"{count.title} - записів: {count.rows}")
        else:
            lines.append(f"{count.title} - {people_count(count.people)}" if count.people else count.title)
    run_report.add(run_report.YOURS, "Не б'ється - виправте ОБЛІК чи інший файл, хибне позначте «Ігнорувати»",
                   _short_path(MISMATCH_REPORT_FILE_NAME), lines=lines, order=0)
    texts = [f"«{count.title}»" for count in counts if count.message]
    if texts:
        run_report.add(run_report.THEIRS, f"Надішліть тексти з-під таблиць: {', '.join(texts)}",
                       _short_path(MISMATCH_REPORT_FILE_NAME), order=1)


def _note_oblik_version():
    """Яку версію ОБЛІК.xlsx взято, - пунктом підсумку: він читається з диска
    перед кожною генерацією, і незбережене в Excel туди не потрапляє."""
    if os.path.isfile(PERSONEL_LIST_FILE_NAME):
        saved = datetime.fromtimestamp(os.path.getmtime(PERSONEL_LIST_FILE_NAME))
        run_report.add(run_report.DONE, f"{os.path.basename(PERSONEL_LIST_FILE_NAME)} прочитано - збережений "
                                        f"{saved:%d.%m о %H:%M}", order=1)


def _generate_all(fetch_date, steps=()):
    """Усі три генератори поспіль в одну теку (перевірка виплат "посада і ВЛК" -
    лише з CHECK_PAYMENT_RULES), далі звірка ОБЛІК для виплат з позначеними
    книгами addons (_ticked_books) і звірки рапортів
    (CHECK_UNIT_REPORTS) й відомостей (CHECK_UNIT_SCHEDULES) підрозділів за
    fetch_date (дата, обрана на старті) - без жодного питання. Кожен генератор
    друкує свій результат, звіти розбіжностей - аркуші одного
    output/mis_match.xlsx, і вони ж - у підсумку (_report_mis_match). Файл,
    заблокований іншою програмою, зупиняє лише свій результат, а не решту.
    Мінімум людей на 30 перевіряється по ОБЛІК для виплат - лише в ньому є
    категорії-числа, - з 1-го числа до fetch_date."""
    print_step("Формую ОБЛІК і Відомість")
    print_heading("ОБЛІК і Відомість")
    _note_oblik_version()
    written = []  # що записано - для підсумку
    try:
        written.append(generate_timesheet(output_file_name=_ALL_PERSONEL_LIST_OUTPUT_FILE_NAME, until=fetch_date)[0])
    except PermissionError as e:
        print_red(str(e))

    payments_output_path = None
    try:
        payments_output_path, _, _ = generate_payments_timesheet(until=fetch_date,
                                                                 check_payment_rules=CHECK_PAYMENT_RULES in steps)
        written.append(payments_output_path)
    except PermissionError as e:
        print_red(str(e))

    try:
        written.append(generate_rop_vop_statement(output_file_name=_ALL_ROP_VOP_STATEMENT_OUTPUT_FILE_NAME,
                                                  until=fetch_date)[0])
    except PermissionError as e:
        print_red(str(e))
    names = ", ".join(os.path.basename(path) for path in written if path)
    if names:
        run_report.add(run_report.DONE, f"Записано: {names}", OUTPUT_DIR, order=1)

    books = _ticked_books(steps)
    if payments_output_path:
        _check_minimum_on_30_in(payments_output_path, fetch_date)
        if books:
            print_step("Звіряю з книгами addons")
            _check_addon_mismatches_in(payments_output_path, fetch_date, books)
    elif books:
        text = "ОБЛІК для виплат не записано, тож з книгами addons його не звірено."
        print_yellow(text)
        run_report.add(run_report.FAILED, text)
    if CHECK_UNIT_REPORTS in steps or CHECK_UNIT_SCHEDULES in steps:
        print_step("Звіряю рапорти й відомості підрозділів")
    _check_unit_documents(fetch_date, CHECK_UNIT_REPORTS in steps, CHECK_UNIT_SCHEDULES in steps,
                          SHOW_OUTSIDERS in steps)
    if not books and addon_files():
        run_report.add(run_report.WAITING, "Книги addons не звірялись: жодної не позначено галочкою", order=3)
    if CHECK_PAYMENT_RULES not in steps and addon_files():
        run_report.add(run_report.WAITING, f"«{PAYMENT_RULES_SHEET_TITLE}» без галочки: не перевірено й виплати не "
                                           "виправлено", order=3)
    _report_mis_match()


def _is_open_elsewhere(path):
    """Чи файл path зараз відкритий в іншій програмі (Excel не дає його
    перезаписати)."""
    try:
        with open(path, "r+b"):
            return False
    except FileNotFoundError:
        return False
    except PermissionError:
        return True


def _wait_until_closed(path):
    """Файл path відкритий в іншій програмі - просить закрити. Повертає False,
    якщо користувач вирішив зупинитись."""
    while _is_open_elsewhere(path):
        if not ask_yes_no(f"{path} відкритий в Excel. Збережіть і закрийте його. Закрили?", default=True):
            return False
    return True


def _confirm_oblik_saved():
    """Кожна генерація читає ОБЛІК.xlsx з диска, тож незбереженого в Excel не
    бачить (реальний випадок 30.12.2026: після "Записати «Ігнорувати» з нього й
    перегенерувати" здавалось, що скрипт тримає в пам'яті старий файл). Файл
    відкритий - просить зберегти, закривати не треба. Повертає False, якщо
    користувач вирішив зупинитись."""
    if not _is_open_elsewhere(PERSONEL_LIST_FILE_NAME):
        return True
    return ask_yes_no(f"{_short_path(PERSONEL_LIST_FILE_NAME)} відкритий в Excel, а скрипт бачить лише збережене. "
                      "Зберегли (Ctrl+S)?", default=True)


def _apply_ignore_marks():
    """"Ігнорувати", обране в mis_match.xlsx минулого запуску, - у
    НАЛАШТУВАННЯ.xlsx (utils/project_settings.add_ignore_marks), і вже цей
    запуск його враховує. Повертає False, якщо записати не вийшло чи користувач
    вирішив зупинитись: output/ тоді не чіпано, і позначки не пропадають."""
    if not os.path.exists(MISMATCH_REPORT_FILE_NAME):
        return True
    if not _wait_until_closed(MISMATCH_REPORT_FILE_NAME):
        return False
    problems = []
    marks = read_marks(MISMATCH_REPORT_FILE_NAME, problems)
    if marks is None:
        text = f"Не вдалося прочитати «Ігнорувати» з {MISMATCH_REPORT_FILE_NAME} - нічого з нього не взято."
        print_yellow(text)
        run_report.add(run_report.YOURS, text, order=1)
        return True
    if problems:
        text = "«Ігнорувати»: не взято вписане - це не дата чи таких днів у рядку немає (пишіть 28.12 чи 26.12-28.12)"
        lines = [f"{problem.name}, аркуш «{problem.sheet}»: {problem.text}" for problem in problems]
        print_yellow(f"{text}: {'; '.join(lines)}")
        run_report.add(run_report.YOURS, text, lines=lines, order=1)
    if not marks:
        return True
    if not _wait_until_closed(MEMORY_BOOK_FILE_NAME):
        return False
    try:
        added = project_settings.add_ignore_marks(MEMORY_BOOK_FILE_NAME, marks)
    except (OSError, ValueError) as e:
        print_red(str(e))
        return False
    if added:
        run_report.add(run_report.DONE, f"«Ігнорувати» вписано в налаштування, записів: {len(added)}",
                       _short_path(MEMORY_BOOK_FILE_NAME), lines=added, order=2)
    constants.reload_ignore_lists()
    return True


def _short_path(path):
    """Шлях від теки проєкту - щоб пункт підсумку не був на пів екрана."""
    try:
        relative = os.path.relpath(path)
    except ValueError:  # інший диск
        return path
    return path if relative.startswith("..") else relative


def _ticked_books(steps):
    """Типи книг addons, позначені в steps; CHECK_ADDONS - усі."""
    return tuple(kind for step, kind in _BOOK_STEPS.items() if step in steps or CHECK_ADDONS in steps)


def _ask_steps():
    """Що зробити цього разу - значення позначених _STEP_GROUPS. Галочки стоять,
    як минулого разу; уперше - лише _ON_BY_DEFAULT. Книг addons немає - галочок
    _NEED_ADDONS теж немає (а позначені пам'ятаються далі)."""
    ticks, outdated = load_memory(MEMORY_BOOK_FILE_NAME)
    remembered = set(ticks)
    has_addons = bool(addon_files())
    choices, shown = [], set()
    for title, steps in _STEP_GROUPS:
        if not has_addons and steps[0][0] in _NEED_ADDONS:
            continue
        choices.append(title)
        if steps[0][0] in _BOOK_STEPS:
            choices.append(("усі книги", tuple(_BOOK_STEPS)))
        choices += [(name, value, _UNTICKED + value not in remembered if value in _ON_BY_DEFAULT
                     else value in remembered) for value, name in steps]
        shown |= {value for value, _name in steps}
    chosen = set(ask_checked("Що зробити цього разу?", choices))
    ticked = chosen | (remembered - shown)
    for value in shown.intersection(_ON_BY_DEFAULT):
        ticked.discard(_UNTICKED + value)
        if value not in chosen:
            ticked.add(_UNTICKED + value)
    if ticked != set(ticks) or outdated:
        labels = {value: f"{title} {name}" for title, steps in _STEP_GROUPS for value, name in steps}
        labels.update({_UNTICKED + value: f"Знято: {labels[value]}" for value in _ON_BY_DEFAULT})
        if not save_memory(MEMORY_BOOK_FILE_NAME, {value: labels.get(value, value) for value in sorted(ticked)}):
            print_grey(f"Галочки не запам'ятано: {MEMORY_BOOK_FILE_NAME} відкритий в Excel.")
    if not has_addons:
        print_blue(_NO_ADDONS_NOTE)
    return chosen


def _fetch_files(fetch_date, steps):
    """Позначене "Отримати з Signal"."""
    if not {FETCH_REPORTS, FETCH_BCHS, FETCH_UNIT_DOCUMENTS} & set(steps):
        return
    print_step("Отримую файли з Signal")
    print_heading("Файли з Signal")
    if FETCH_REPORTS in steps:
        _sync_reports_from_signal(fetch_date)
    if FETCH_BCHS in steps:
        _fetch_bchs_files(fetch_date)
    if FETCH_UNIT_DOCUMENTS in steps:
        _fetch_unit_documents(fetch_date)


def _run_checks(fetch_date, steps, fetched):
    """"Ігнорувати" з минулого mis_match.xlsx - у налаштування, тоді генерація й
    звірки, а наприкінці - підсумок. fetched - те, що знайшло отримання файлів.
    Повертає False, якщо користувач вирішив зупинитись (output/ не чіпано)."""
    report = fetched.copy()
    with run_report.collecting(report):
        if not _apply_ignore_marks():
            return False
        clear_output_directory(OUTPUT_DIR)
        _note_reports_after(fetch_date)
        _generate_all(fetch_date, steps)
    print_report(report, f"Підсумок за {fetch_date:%d.%m.%Y}")
    return True


def _ask_what_to_open(fetch_date, steps, fetched=None):
    """Єдине питання наприкінці (рішення користувача 28.12.2026). Відкрито файл
    розбіжностей - те саме питання ще раз, уже з пунктом про "Ігнорувати":
    обране там вписується в налаштування, і все генерується знову - без нового
    запуску."""
    opened = False
    while True:
        has_report = os.path.exists(MISMATCH_REPORT_FILE_NAME)
        choices = [{"name": "Записати «Ігнорувати» з нього й перегенерувати (спершу збережіть і закрийте файл)",
                    "value": APPLY_IGNORE}] if opened and has_report else []
        choices += [{"name": f"{MISMATCH_REPORT_FILE_NAME} - розбіжності", "value": OPEN_REPORT}] if has_report else []
        choices += [
            {"name": f"Теку {OUTPUT_DIR}", "value": OPEN_OUTPUT},
            {"name": "Нічого, а зберегти копію resources та output в іншій теці", "value": SAVE_COPY},
            {"name": "Нічого", "value": OPEN_NOTHING},
        ]
        choice = ListPrompt(message="Що далі?" if opened else "Що відкрити?", choices=choices,
                            default=choices[0]["value"] if has_report else OPEN_NOTHING).execute()
        if choice == OPEN_REPORT:
            open_file(MISMATCH_REPORT_FILE_NAME)
            opened = True
            continue
        if choice == APPLY_IGNORE:
            if _confirm_oblik_saved() and _run_checks(fetch_date, steps, fetched or run_report.RunReport()):
                opened = False
            continue
        if choice == OPEN_OUTPUT:
            open_folder(OUTPUT_DIR)
        elif choice == SAVE_COPY:
            _backup_resources_and_output()
        return


def _backup_resources_and_output():
    """Ручний знімок поточних resources/ і output/ в обрану теку (напр. перед
    початком нового місяця)."""
    chosen_folder = pick_folder("Оберіть папку, куди зберегти resources та output")
    if not chosen_folder:
        print_yellow("Папку не обрано - resources та output нікуди не збережено.")
        return
    try:
        target_dir = backup_resources_and_output(chosen_folder, REPORT_DIR, RESOURCES_DIR, OUTPUT_DIR)
    except OSError as e:
        print_red(str(e))
        return
    if target_dir is None:
        print_red(f"У {REPORT_DIR} не знайдено жодного рапорту з розпізнаваною датою - не вдалось назвати нову підтеку.")
    else:
        print_green(target_dir)


def main():
    # Найперше - одна дата на все (рішення користувача): рапорти й відомості
    # ВОП-РОП - до неї включно (і отримання, і генерація: пізніші, що лишились
    # у теках з попереднього запуску, не читаються), файли БЧС - за неї, правило "на 30" - з 1-го
    # числа по неї, звірка з addons - з першої дати Табеля (останній день
    # попереднього місяця) по неї. Учора, сьогодні чи "Обрати дату" - тоді
    # поле для дати.
    fetch_date = ask_recent_date(_DATE_QUESTION, today=date.today())
    if not _offer_new_month(fetch_date):
        sys.exit(0)
    choice = ListPrompt(message="Що зробити?", choices=_GENERATE_CHOICES, default=GENERATE_ALL).execute()
    if choice == STOP_SCRIPT:  # ще до очищення output/
        sys.exit(0)
    # Усе питається тут: далі скрипт працює сам, відповідей не чекає.
    steps = _ask_steps()
    if not _confirm_oblik_saved():
        sys.exit(0)
    fetched = run_report.RunReport()
    with run_report.collecting(fetched):
        _fetch_files(fetch_date, steps)
    if not _run_checks(fetch_date, steps, fetched):
        sys.exit(0)
    _ask_what_to_open(fetch_date, steps, fetched)


if __name__ == "__main__":
    main()
