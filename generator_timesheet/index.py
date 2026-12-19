import os
import sys
import warnings
from collections import Counter
from datetime import date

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
    COMMANDERS_MESSAGE_FILE_NAME,
    INFORMATION_UNIT_DIR,
    INFORMATION_UNIT_KEEP_FILE_NAME,
    MISMATCH_REPORT_FILE_NAME,
    MONEY_PROJECT_RESOURCES_DIR,
    MONEY_PROJECT_SHEET_NAME,
    OCR_CACHE_DAYS,
    OCR_CACHE_DIR,
    OUTPUT_DIR,
    PAYMENTS_REVIEW_FILE_NAME,
    REPORT_DIR,
    REPORT_UNIT_DIR,
    REPORTS_SIGNAL_GROUP_NAME,
    RESOURCES_DIR,
    REVIEW_FILE_NAME,
    SCHEDULE_UNIT_DIR,
    UNIT_REPORTS_IGNORE_LIST,
    UNIT_SCHEDULES_IGNORE_LIST,
)
from content.addon_mismatch_checker import is_warning_only, only_names_differ
from content.bchs_subdivisions import missing_subdivisions
from content.commander_message import UNIT_REPORTS_SOURCE, UNIT_SCHEDULES_SOURCE, update_message_file
from content.information_unit_reader import read_information_unit_snapshot
from content.mismatch_workbook import UNIT_REPORTS_SHEET_TITLE, UNIT_SCHEDULES_SHEET_TITLE
from content.oblik_timesheet import export_for_money_project
from content.ocr_engine import prune_cache
from content.signal_bchs import SignalFetchError, fetch_bchs_files
from content.signal_reports import sync_reports_and_schedules
from content.signal_unit_files import fetch_unit_documents
from content.unit_documents import REPORT_KIND, SCHEDULE_KIND, roster_people, snapshot_people
from content.unit_report_checker import MESSAGE_HEADER as UNIT_REPORTS_MESSAGE_HEADER
from content.unit_report_checker import check_unit_reports, write_unit_reports_sheet
from content.unit_report_checker import message_entries as unit_report_message_entries
from content.unit_schedule_checker import MESSAGE_HEADER as UNIT_SCHEDULES_MESSAGE_HEADER
from content.unit_schedule_checker import check_unit_schedules, write_unit_schedules_sheet
from content.unit_schedule_checker import message_entries as unit_schedule_message_entries
from generators.check_addon_mismatches import addon_files, check_addon_mismatches_file, cross_check_addons
from generators.generate_payments_timesheet import check_minimum_on_30_file, generate_payments_timesheet
from generators.generate_rop_vop_statement import generate_rop_vop_statement
from generators.generate_timesheet import generate_timesheet
from utils.backup import backup_resources_and_output
from utils.folder_picker import pick_file, pick_folder
from utils.logging_utils import print_green, print_red, print_yellow
from utils.output_folder import clear_information_unit_directory, clear_output_directory, open_file, open_folder
from utils.progress_line import ProgressLine
from utils.prompts import ask_recent_date, ask_yes_no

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

GENERATE_PERSONEL_LIST = "personel_list"
GENERATE_PAYMENTS_LIST = "payments_list"
GENERATE_ROP_VOP_STATEMENT = "rop_vop_statement"
GENERATE_ALL = "generate_all"
CHECK_MINIMUM_ON_30 = "check_minimum_on_30"
CHECK_ADDON_MISMATCH = "check_addon_mismatch"
CHECK_UNIT_DOCUMENTS = "check_unit_documents"
CROSS_CHECK_ADDONS = "cross_check_addons"
STOP_SCRIPT = "stop_script"

_GENERATE_CHOICES = [
    {"name": "Згенерувати все", "value": GENERATE_ALL},
    {"name": "Припинити скрипт", "value": STOP_SCRIPT},
    {"name": "Перевірка: мінімум людей підрозділу на 30 до обраної дати (без запису ОБЛІК)", "value": CHECK_MINIMUM_ON_30},
    {"name": "Перевірка: звірка Облік.xlsx з addons до обраної дати (resources/addons, без запису ОБЛІК)",
     "value": CHECK_ADDON_MISMATCH},
    {"name": "Перевірка: рапорти й відомості підрозділів за обрану дату (без запису ОБЛІК)",
     "value": CHECK_UNIT_DOCUMENTS},
    {"name": "Звірити додатки (resources/addons) між собою", "value": CROSS_CHECK_ADDONS},
    {"name": "Файл ОБЛІК для виплат з БЧС", "value": GENERATE_PAYMENTS_LIST},
    {"name": "Файл обліку особового складу (ОБЛІК.xlsx)", "value": GENERATE_PERSONEL_LIST},
    {"name": "Відомість РОП/ВОП", "value": GENERATE_ROP_VOP_STATEMENT},
]

_HANDLERS = {
    GENERATE_PERSONEL_LIST: generate_timesheet,
    GENERATE_PAYMENTS_LIST: generate_payments_timesheet,
}

# Файл "Потребує ручної перевірки", який пише відповідний генератор, коли
# його викликано без аргументів.
_REVIEW_FILE_NAME_BY_CHOICE = {
    GENERATE_PERSONEL_LIST: REVIEW_FILE_NAME,
    GENERATE_PAYMENTS_LIST: PAYMENTS_REVIEW_FILE_NAME,
}

# "Згенерувати все" кладе всі результати в одну теку. Обидва ОБЛІК за
# замовчуванням називаються "ОБЛІК.xlsx", тож стройовий отримує власну
# назву, а Відомість - фіксовану замість "підрозділ + місяць" (так попросив
# користувач).
_ALL_PERSONEL_LIST_OUTPUT_FILE_NAME = os.path.join(OUTPUT_DIR, "ОБЛІК по стройовій.xlsx")
_ALL_ROP_VOP_STATEMENT_OUTPUT_FILE_NAME = os.path.join(OUTPUT_DIR, "Відомість 170_70.xlsx")

_PICK_OBLIK_FILE = "pick_oblik_file"
_PAYMENTS_SUFFIX = " (для виплат)"
# Замість питання "Здійснити звірку з addons?", коли книг addons немає.
_NO_ADDONS_NOTE = "Немає книг в resources\\addons додайте папку з книгами для додаткової перевірки."
# Перше питання скрипта: дата не лише для завантаження файлів, а й кінець
# перевірок ОБЛІК - "на 30" і звірки з addons (рішення користувача 08.12.2026).
_DATE_QUESTION = "Оберіть дату, по яку включно отримати файли й перевірити ОБЛІК (БЧС - за цю дату)"


def _open_if_confirmed(file_path):
    """Питає, чи відкрити file_path (Enter - так). Після "Так" скрипт
    завершується: користувач іде працювати з цим файлом, решта кроків - у
    наступному запуску. "Ні" - скрипт іде далі."""
    if ask_yes_no(f"Відкрити {file_path}?", default=True):
        open_file(file_path)
        sys.exit(0)


def _people_word(count):
    """1 людина, 2 людини, 5 людей (21 людина, 11 людей)."""
    if count % 10 == 1 and count % 100 != 11:
        return "людина"
    if count % 10 in (2, 3, 4) and count % 100 not in (12, 13, 14):
        return "людини"
    return "людей"


def _period_text(check):
    """"з 01.12.2026 по 08.12.2026" - період правила "на 30" (MinimumOn30Check)."""
    if check.first_day is None:
        return "за період"
    return f"з {check.first_day:%d.%m.%Y} по {check.last_day:%d.%m.%Y}"


def _check_minimum_on_30_in(file_path, until=None):
    """Правило "мінімум людей підрозділу на 30" для файлу ОБЛІК для виплат
    (рішення користувача): жовтим - скільки людей на 30 з 1-го числа місяця до
    until (дата, обрана на старті; None - увесь місяць) і кожен підрозділ, де
    їх менше за "Мінімум на 30" ("6 з 7 очікуваних"). Лише друк, без питань:
    решта кроків "Згенерувати все" не зупиняється."""
    try:
        check = check_minimum_on_30_file(file_path, until=until)
    except (PermissionError, ValueError) as e:
        print_red(str(e))
        return
    print_yellow(f"На 30 {_period_text(check)}: {check.people_count} {_people_word(check.people_count)}.")
    if not check.has_minimums:
        print_yellow(f'"Мінімум на 30" не задано для жодного підрозділу - мінімум не перевірено (resources/'
                     f'{SETTINGS_FILE_NAME}, аркуш "Загальні", таблиця "Підрозділи", колонка "Мінімум на 30").')
        return
    for shortfall in check.shortfalls:
        print_yellow(f"{shortfall['subdivision']}: у підрозділі менше людей на 30, ніж зазначено - "
                     f"{shortfall['count']} з {shortfall['minimum']} очікуваних.")
    if not check.shortfalls:
        print_green(f"У кожному підрозділі людей на 30 {_period_text(check)} не менше, ніж зазначено.")


def _pick_and_check_minimum_on_30(until=None):
    picked_file = pick_file("Оберіть файл ОБЛІК для виплат для перевірки", initial_dir=RESOURCES_DIR)
    if not picked_file:
        print_red("Файл не обрано - перевірку не виконано.")
        return
    _check_minimum_on_30_in(picked_file, until)


def _print_unrecognized_addons(paths):
    kinds = ", ".join(f"ні {name}" for name in ADDON_BOOK_KINDS.values())
    for path in paths:
        print_red(f"{os.path.basename(path)} - не розпізнано ({kinds}) - пропущено.")


def _print_missing_books(names):
    """Книги якогось типу немає в addons - це не помилка: звірено решту."""
    if names:
        print_yellow(f"У {ADDONS_DIR} немає: {', '.join(names)} - звірено без них.")


def _print_implausible_dates(records):
    """Записи addons з датою, надто далекою в майбутньому
    (ADDON_IMPLAUSIBLE_FUTURE_DAYS), чи з кінцем раніше за початок - найпевніше,
    помилка в році. Розбіжності через них хибні, а виправляти треба саму книгу,
    тож друкуємо файл, аркуш і ПІБ."""
    if not records:
        return
    print_red(
        f"Підозрілі дати в addons (пізніше за сьогодні більш ніж на {ADDON_IMPLAUSIBLE_FUTURE_DAYS} дн. чи кінець "
        "раніше за початок - ймовірно, помилка в році; розбіжності через них хибні - виправте у файлі):"
    )
    for record in records:
        end = f"{record['end_date']:%d.%m.%Y}" if record.get("end_date") else "не вказано"
        print_red(f"  {record['source_file']}, аркуш «{record['source_sheet']}»: {record['pib_raw']} - "
                  f"{record['start_date']:%d.%m.%Y}-{end}")


def _checked_days_text(checked_days):
    """" - дні з 30.11.2026 по 08.12.2026" (AddonCheckResult.checked_days)."""
    if not checked_days:
        return " - жодного дня Табеля до обраної дати"
    first_day, last_day = checked_days
    return f" - дні з {first_day:%d.%m.%Y} по {last_day:%d.%m.%Y}"


def _check_addon_mismatches_in(oblik_path, until=None):
    """Звіряє аркуш "Табель" файлу oblik_path з усіма книгами resources/addons
    (тип кожної розпізнається за вмістом), друкує результат і пропонує
    відкрити mis_match.xlsx. until - дата, обрана на старті: звіряються дні
    Табеля з першої колонки-дати (останній день попереднього місяця) по неї
    включно (рішення користувача)."""
    if not addon_files():
        print_red(f"У {ADDONS_DIR} немає жодної книги Excel - перевірку не виконано.")
        return
    try:
        result = check_addon_mismatches_file(oblik_path, report_dir=REPORT_DIR, until=until)
    except (PermissionError, ValueError) as e:
        print_red(str(e))
        return
    _print_unrecognized_addons(result.unrecognized_files)
    if not result.checked_files:
        return
    print_green("Звірено з: " + ", ".join(os.path.basename(path) for path in result.checked_files)
                + _checked_days_text(result.checked_days) + ".")
    _print_missing_books(result.missing_books)
    _print_implausible_dates(result.implausible_date_records)
    if result.report_path is None:
        print_green("Розбіжностей з addons не знайдено.")
        return

    # Справжні розбіжності - червоним, а записи лише з попередженням
    # (відпустка без "Куди вибув", без БЗВП на 30/70/100/170, статуси
    # збігаються) - окремо жовтим. Різниця
    # лише в написанні ПІБ - не розбіжність періоду, а окрема таблиця звіту.
    warning_records = [record for record in result.period_mismatches if is_warning_only(record)]
    error_records = [record for record in result.period_mismatches
                     if not is_warning_only(record) and not only_names_differ(record)]
    misspelled_records = [record for record in result.period_mismatches if record.get("misspelled")]
    if misspelled_records:
        print_red(f"{len(misspelled_records)} людей з іншим написанням ПІБ у книгах addons - таблиця "
                  f"\"Невідповідності ПІБ\" у {result.report_path}")
    if result.rank_mismatches:
        print_red(f"{len(result.rank_mismatches)} людей зі ЗВАННЯМ в ОБЛІК не таким, як на Алф1 (book61) - таблиця "
                  f"\"Невідповідності звання\" у {result.report_path}")
    if result.position_mismatches:
        print_red(f"{len(result.position_mismatches)} людей з ПОСАДОЮ в ОБЛІК не такою, як на Алф1 (book61) - таблиця "
                  f"\"Невідповідності посади\" у {result.report_path}")
    if error_records or result.unmapped_people:
        by_file = Counter(record["source_file"] for record in error_records)
        per_file = ", ".join(f"{name} - {count}" for name, count in by_file.items())
        print_red(
            f"{len(error_records)} розбіжність(ей) періодів{f' ({per_file})' if per_file else ''}, "
            f"{len(result.unmapped_people)} нерозпізнаних статусів Алф2 - див. {result.report_path} "
            "(окремий аркуш на кожен файл addons)"
        )
    if warning_records:
        print_yellow(
            f"{len(warning_records)} попередження (не помилка): відпустка в book61 без \"Куди вибув\" чи "
            f"людина без БЗВП (book61, Алф1) на 30/70/100/170 - жовтим у {result.report_path}"
        )
    _open_if_confirmed(result.report_path)


def _pick_and_check_addon_mismatches(until=None):
    """Користувач сам обирає файл ОБЛІК, книги addons беруться всі, без діалогу."""
    picked_oblik = pick_file("Оберіть файл ОБЛІК (аркуш Табель) для звірки", initial_dir=RESOURCES_DIR)
    if not picked_oblik:
        print_red("Файл ОБЛІК не обрано - перевірку не виконано.")
        return
    _check_addon_mismatches_in(picked_oblik, until)


def _choose_and_check_addon_mismatches(generated_obliks, until=None):
    """Після "Здійснити звірку з addons? Так": перевірити ОБЛІК, згенерований
    у цьому прогоні (generated_obliks - [(назва, шлях)], для виплат першим),
    чи обрати файл діалогом. Якщо нічого не згенеровано - одразу діалог.
    until - дата, обрана на старті (_check_addon_mismatches_in)."""
    if not generated_obliks:
        _pick_and_check_addon_mismatches(until)
        return
    picked = ListPrompt(
        message="Який файл ОБЛІК звірити з addons?",
        choices=[{"name": f"Перевірити згенерований {name}", "value": path} for name, path in generated_obliks]
        + [{"name": "Обрати файл ОБЛІК (.xlsx)", "value": _PICK_OBLIK_FILE}],
        default=generated_obliks[0][1],
    ).execute()
    if picked == _PICK_OBLIK_FILE:
        _pick_and_check_addon_mismatches(until)
    else:
        _check_addon_mismatches_in(picked, until)


def _cross_check_addons():
    """Звіряє книги resources/addons між собою (без Табеля), друкує результат і
    пропонує відкрити mis_match.xlsx (аркуші "між собою - <книга>")."""
    try:
        result = cross_check_addons()
    except (PermissionError, ValueError) as e:
        print_red(str(e))
        return
    _print_unrecognized_addons(result.unrecognized_files)
    if len(result.checked_files) < 2:
        print_red(f"У {ADDONS_DIR} менше двох розпізнаних книг - звіряти між собою нічого.")
        return
    print_green("Звірено між собою: " + ", ".join(os.path.basename(path) for path in result.checked_files))
    _print_missing_books(result.missing_books)
    _print_implausible_dates(result.implausible_date_records)
    if result.report_path is None:
        print_green("Розбіжностей між книгами addons не знайдено.")
        return
    by_pair = Counter(" і ".join(record["files"]) for record in result.conflicts)
    print_red(
        "Розбіжності між книгами (людей): "
        + ", ".join(f"{pair} - {count}" for pair, count in by_pair.items())
        + f" - див. {result.report_path} (аркуш на кожен файл: його порівняння з усіма іншими)"
    )
    _open_if_confirmed(result.report_path)


def _dates_text(days):
    return ", ".join(day.strftime("%d.%m") for day in days)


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
        print_green(f"Signal, {result.label}: " + ", ".join(parts) + ".")
        for file_name in result.failed:
            print_red(f"Signal, {result.label}: не вдалося завантажити {file_name}.")
        if result.missing:
            print_red(_missing_files_message(result))


def _fetch_bchs_files(bchs_date):
    """Очищає INFORMATION_UNIT_DIR (крім INFORMATION_UNIT_KEEP_FILE_NAME) і
    завантажує туди файли БЧС за bchs_date (дата, обрана на старті) з групи
    Signal. Очікувані збої (Signal не встановлено, групу не знайдено)
    друкуються червоним, і скрипт іде далі зі старою чи порожньою текою."""
    date_text = bchs_date.strftime("%d.%m.%Y")
    clear_information_unit_directory(INFORMATION_UNIT_DIR, INFORMATION_UNIT_KEEP_FILE_NAME)
    try:
        fetched = fetch_bchs_files(bchs_date, INFORMATION_UNIT_DIR)
    except SignalFetchError as e:
        print_red(str(e))
        return
    if not fetched:
        print_red(f"Жодного файлу БЧС за {date_text} у групі Signal не знайдено.")
        return
    print_green(f"Завантажено {len(fetched)} файл(ів) БЧС за {date_text}.")
    for subdivision in missing_subdivisions(fetched):
        print_red(f"Немає файлу БЧС підрозділу {subdivision.upper()} за {date_text}.")


def _unit_ocr_cache():
    """Тека постійного кешу розпізнавання (constants.OCR_CACHE_DIR) - уже без
    записів, старших за OCR_CACHE_DAYS днів."""
    prune_cache(OCR_CACHE_DIR, OCR_CACHE_DAYS)
    return OCR_CACHE_DIR


def _fetch_unit_documents(day):
    """Рапорти й відомості РОП-ВОП підрозділів за day (дата, обрана на старті)
    з групи Signal, тієї самої, що й файли БЧС, - у REPORT_UNIT_DIR/ДД.ММ.РРРР і
    SCHEDULE_UNIT_DIR/ДД.ММ.РРРР. Рапорт подають усі підрозділи: скільки
    підрозділів з усіх його надали, а кожен без рапорту - червоним (рішення
    користувача 15.12.2026). Про відомості - лише скільки завантажено: немає
    відомості - отже, ніхто з підрозділу не на РОП/ВОП/ТОТ/ТМП, це не
    помилка. Червоним і файли, яких не вдалося прочитати. Очікувані збої
    (Signal недоступний) друкуються червоним, і скрипт іде далі."""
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
        print_green(text)
        for unit in result.missing:
            print_red(f"Немає рапорту підрозділу {unit.upper()} за {date_text}.")
    else:
        print_red(f"Жодного рапорту підрозділу за {date_text} у групі Signal не знайдено.")
    schedules = result.saved.get(SCHEDULE_KIND, [])
    if schedules:
        print_green(f"Завантажено відомостей підрозділів за {date_text}: {len(schedules)}.")
    for name, reason in result.unclassified:
        print_red(f"Signal: {name} - не вдалося визначити, рапорт це чи відомість ({reason}), - не збережено.")
    for name in result.failed:
        print_red(f"Signal: не вдалося завантажити {name}.")


def _check_unit_reports(day, roster, bchs_people):
    """Рапорти підрозділів за day проти рапорту батальйону (content/
    unit_report_checker.py): друк, аркуш "Рапорти підрозділів" (лише з
    розбіжностями) і розділ у Повідомлення_командирам.txt. Повертає шлях
    mis_match.xlsx, якщо аркуш записано."""
    with ProgressLine("Звіряю рапорти підрозділів") as line:
        check = check_unit_reports(day, REPORT_UNIT_DIR, REPORT_DIR, roster, extra_people=bchs_people,
                                   cache_dir=_unit_ocr_cache(), progress=line.show, ignore=UNIT_REPORTS_IGNORE_LIST)
    if check.error:
        # Тека дати порожня - звіряти просто нічого (жовтим); немає рапорту
        # батальйону - звірки не буде (червоним).
        (print_yellow if check.no_files else print_red)(check.error)
        return None
    read = sum(1 for report in check.reports if report.is_read)
    print_green(f"Рапорти підрозділів за {day:%d.%m.%Y}: прочитано {read} з {len(check.reports)}.")
    for item in check.unread:
        print_red(f"Рапорт {item['file']} не перевірено: {item['reason']}.")
    try:
        path = write_unit_reports_sheet(check, MISMATCH_REPORT_FILE_NAME)
    except PermissionError as e:
        print_red(str(e))
        return None
    if check.mismatches:
        print_red(f"Розбіжностей рапортів підрозділів з рапортом батальйону: {len(check.mismatches)} - див. "
                  f"{path}, аркуш «{UNIT_REPORTS_SHEET_TITLE}».")
    else:
        print_green("Розбіжностей рапортів підрозділів з рапортом батальйону не знайдено.")
    _print_manual_rows("Рядків скану рапортів для ручної перевірки", check.manual, path, UNIT_REPORTS_SHEET_TITLE)
    _write_unit_message(UNIT_REPORTS_SOURCE, unit_report_message_entries(check),
                        UNIT_REPORTS_MESSAGE_HEADER.format(day=day))
    return path


def _print_manual_rows(title, manual, sheet_path, sheet_title):
    """Рядки скану, де людину не впізнано: є аркуш - лише скільки їх і де;
    аркуша немає (розбіжностей немає, рішення користувача 18.12.2026) - самі
    рядки жовтим, щоб вони не губились."""
    if not manual:
        return
    if sheet_path:
        print_yellow(f"{title}: {len(manual)} - див. {sheet_path}, аркуш «{sheet_title}».")
        return
    print_yellow(f"{title}: {len(manual)}:")
    for item in manual:
        print_yellow(f"  {item['file']}: {item['text']}")


def _write_unit_message(source, entries, header):
    """Розділ звірки підрозділів у output/Повідомлення_командирам.txt -
    під повідомленням за звірками з БЧС (прохання користувача 18.12.2026)."""
    try:
        path = update_message_file(COMMANDERS_MESSAGE_FILE_NAME, source, entries, header=header)
    except PermissionError as e:
        print_red(str(e))
        return
    if path:
        print_green(f"Повідомлення командирам підрозділів - {path}")


def _check_unit_schedules(day, roster, snapshot):
    """Відомості РОП-ВОП підрозділів за day проти ТАБЕЛЬ файлів БЧС (content/
    unit_schedule_checker.py): аркуш "Відомості підрозділів" (лише з
    розбіжностями) і розділ у Повідомлення_командирам.txt. У консолі -
    лише скільки прочитано, непрочитані файли й рядки скану для ручної
    перевірки; розбіжності видно на аркуші й у повідомленні (прохання
    користувача 15.12.2026). Людей, яких немає ні в ОБЛІК, ні в БЧС, показати
    чи ні - питання в терміналі (18.12.2026). Немає відомостей - нічого не
    друкується: ніхто не на РОП/ВОП/ТОТ/ТМП. Повертає шлях mis_match.xlsx,
    якщо аркуш записано."""
    with ProgressLine("Звіряю відомості підрозділів") as line:
        check = check_unit_schedules(day, SCHEDULE_UNIT_DIR, INFORMATION_UNIT_DIR, roster, snapshot=snapshot,
                                     cache_dir=_unit_ocr_cache(), progress=line.show,
                                     ignore=UNIT_SCHEDULES_IGNORE_LIST)
    if check.error:
        if not check.no_files:
            print_red(check.error)
        return None
    read = sum(1 for schedule in check.schedules if schedule.is_read)
    print_green(f"Відомості підрозділів за {day:%d.%m.%Y}: прочитано {read} з {len(check.schedules)}.")
    for item in check.unread:
        print_red(f"Відомість {item['file']} не перевірено: {item['reason']}.")
    # Прохання користувача 18.12.2026: чи показувати (на аркуші й у
    # повідомленні командирам) людей відомостей, яких немає ні в ОБЛІК, ні в
    # БЧС, - їх буває багато (напр. уся рота, якої ще немає в ОБЛІК).
    show_outsiders = bool(check.outsiders) and ask_yes_no(
        f"Показати людей з відомостей, яких немає ні в ОБЛІК, ні в БЧС ({len(check.outsiders)})?", default=False)
    try:
        path = write_unit_schedules_sheet(check, MISMATCH_REPORT_FILE_NAME, show_outsiders=show_outsiders)
    except PermissionError as e:
        print_red(str(e))
        return None
    _print_manual_rows("Рядків скану відомостей для ручної перевірки", check.manual, path, UNIT_SCHEDULES_SHEET_TITLE)
    _write_unit_message(UNIT_SCHEDULES_SOURCE, unit_schedule_message_entries(check, with_outsiders=show_outsiders),
                        UNIT_SCHEDULES_MESSAGE_HEADER.format(day=day))
    return path


def _check_unit_documents(day):
    """Обидві звірки підрозділів за day (рапорти й відомості). Повертає шлях
    mis_match.xlsx, якщо записано хоч один їхній аркуш, інакше None."""
    roster = roster_people()
    snapshot, _skipped = read_information_unit_snapshot(INFORMATION_UNIT_DIR)
    written = [_check_unit_reports(day, roster, snapshot_people(snapshot)),
               _check_unit_schedules(day, roster, snapshot)]
    return next((path for path in written if path), None)


def _generate_all(fetch_date=None):
    """Усі три генератори поспіль в одну теку, далі звірки рапортів і
    відомостей підрозділів за fetch_date (дата, обрана на старті). Самі ОБЛІК
    і Відомість не пропонується відкрити (кожен генератор друкує свій
    результат). Звіти розбіжностей - аркуші одного output/mis_match.xlsx, тож
    відкрити його пропонується один раз, у кінці: відкритий в Excel файл не
    дав би дописати наступні аркуші. "Так" завершує скрипт, решта кроків - у
    наступному запуску. Файл, заблокований іншою програмою, зупиняє лише свій
    результат, а не решту. Мінімум людей на 30 перевіряється по ОБЛІК для
    виплат - лише в ньому є категорії-числа, - з 1-го числа до fetch_date.
    Повертає [(назва, шлях)] згенерованих ОБЛІК, для виплат першим."""
    generated_obliks = []
    mismatch_paths = []
    try:
        personel_output_path, _ = generate_timesheet(output_file_name=_ALL_PERSONEL_LIST_OUTPUT_FILE_NAME)
    except PermissionError as e:
        print_red(str(e))
    else:
        generated_obliks.append((os.path.basename(personel_output_path), personel_output_path))

    try:
        payments_output_path, _, mismatch_report_path = generate_payments_timesheet(on_30_until=fetch_date)
    except PermissionError as e:
        print_red(str(e))
    else:
        generated_obliks.insert(0, (os.path.basename(payments_output_path) + _PAYMENTS_SUFFIX, payments_output_path))
        if mismatch_report_path:
            mismatch_paths.append(mismatch_report_path)
        _check_minimum_on_30_in(payments_output_path, fetch_date)

    try:
        _statement_path, _people_count, schedule_mismatch_path = generate_rop_vop_statement(
            output_file_name=_ALL_ROP_VOP_STATEMENT_OUTPUT_FILE_NAME,
        )
    except PermissionError as e:
        print_red(str(e))
    else:
        # Відомість не збережено через розбіжності - звіт однаково треба відкрити.
        if schedule_mismatch_path:
            mismatch_paths.append(schedule_mismatch_path)

    unit_mismatch_path = _check_unit_documents(fetch_date or date.today())
    if unit_mismatch_path:
        mismatch_paths.append(unit_mismatch_path)
    if mismatch_paths and os.path.exists(mismatch_paths[-1]):
        _open_if_confirmed(mismatch_paths[-1])
    return generated_obliks


def _generate_rop_vop_statement():
    """Відомість РОП/ВОП. Якщо звірка з resources/schedule знайшла
    розбіжності, Відомість не зберігається - тоді пропонується відкрити звіт
    розбіжностей."""
    try:
        output_path, _people_count, schedule_mismatch_path = generate_rop_vop_statement()
    except PermissionError as e:
        print_red(str(e))
        return
    _open_if_confirmed(output_path if output_path is not None else schedule_mismatch_path)


def _generate_oblik(choice, fetch_date=None):
    """Один файл ОБЛІК - стройовий чи для виплат. Пропонує відкрити спершу
    "Потребує ручної перевірки" (якщо є зауваження) або сам ОБЛІК, далі звіт
    розбіжностей з БЧС (для виплат). Повертає [(назва, шлях)] згенерованого
    ОБЛІК (порожній список, якщо не вдалося). fetch_date - дата, обрана на
    старті: до неї рахується правило "на 30" в ОБЛІК для виплат."""
    is_payments = choice == GENERATE_PAYMENTS_LIST
    try:
        output_path, unresolved, *extra = (_HANDLERS[choice](on_30_until=fetch_date) if is_payments
                                           else _HANDLERS[choice]())
    except PermissionError as e:
        # Напр. ОБЛІК.xlsx відкритий в Excel. Самі нічого не закриваємо, щоб
        # не втратити незбережені зміни.
        print_red(str(e))
        return []

    generated_obliks = [(os.path.basename(output_path) + (_PAYMENTS_SUFFIX if is_payments else ""), output_path)]
    if is_payments:
        # У стройовому ОБЛІК - статуси, а не категорії-числа: на 30 там
        # нікого, і кожен підрозділ мав би "0 з N".
        _check_minimum_on_30_in(output_path, fetch_date)
    _open_if_confirmed(_REVIEW_FILE_NAME_BY_CHOICE[choice] if unresolved else output_path)

    mismatch_report_path = extra[0] if extra else None  # лише generate_payments_timesheet
    if mismatch_report_path:
        _open_if_confirmed(mismatch_report_path)
    if is_payments and not unresolved and not mismatch_report_path:
        _offer_export_for_money_project(output_path)
    return generated_obliks


def _offer_export_for_money_project(output_path):
    """Повністю чистий прогін "ОБЛІК для виплат" (ні зауважень, ні
    розбіжностей) можна записати ще кудись - теку користувач обирає
    діалогом, MONEY_PROJECT_RESOURCES_DIR - лише стартова тека діалогу."""
    if not ask_yes_no(f"Записати {output_path}?", default=False):
        return
    chosen_folder = pick_folder("Оберіть папку, куди записати файл", initial_dir=MONEY_PROJECT_RESOURCES_DIR)
    if not chosen_folder:
        print_red("Папку не обрано - файл нікуди не записано.")
        return
    target_path = os.path.join(chosen_folder, os.path.basename(output_path))
    try:
        export_for_money_project(output_path, target_path, MONEY_PROJECT_SHEET_NAME)
    except PermissionError as e:
        print_red(str(e))
    else:
        print_green(target_path)


def _backup_resources_and_output():
    """Ручний знімок поточних resources/ і output/ в обрану теку (напр. перед
    початком нового місяця)."""
    chosen_folder = pick_folder("Оберіть папку, куди зберегти resources та output")
    if not chosen_folder:
        print_red("Папку не обрано - resources та output нікуди не збережено.")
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
    # ВОП-РОП - до неї включно, файли БЧС - за неї, правило "на 30" - з 1-го
    # числа по неї, звірка з addons - з першої дати Табеля (останній день
    # попереднього місяця) по неї. Учора, сьогодні чи "Обрати дату" - тоді
    # поле для дати.
    fetch_date = ask_recent_date(_DATE_QUESTION, today=date.today())
    if ask_yes_no("Отримати файли resources/report та resources/schedule?", default=False):
        _sync_reports_from_signal(fetch_date)
    if ask_yes_no("Отримати файли БЧС?", default=False):
        _fetch_bchs_files(fetch_date)
    if ask_yes_no("Отримати рапорти й відомості підрозділів?", default=False):
        _fetch_unit_documents(fetch_date)

    choice = ListPrompt(message="Що зробити?", choices=_GENERATE_CHOICES, default=GENERATE_ALL).execute()
    if choice == STOP_SCRIPT:  # ще до очищення output/
        sys.exit(0)
    if choice == CROSS_CHECK_ADDONS:
        # Лише звірка книг addons між собою, і кінець - як і колись окремим
        # питанням на старті: output/ не очищається, решти питань немає.
        _cross_check_addons()
        sys.exit(0)
    clear_output_directory(OUTPUT_DIR)

    generated_obliks = []
    if choice == CHECK_MINIMUM_ON_30:
        _pick_and_check_minimum_on_30(fetch_date)
    elif choice == CHECK_ADDON_MISMATCH:
        _pick_and_check_addon_mismatches(fetch_date)
    elif choice == CHECK_UNIT_DOCUMENTS:
        unit_mismatch_path = _check_unit_documents(fetch_date)
        if unit_mismatch_path:
            _open_if_confirmed(unit_mismatch_path)
    elif choice == GENERATE_ALL:
        generated_obliks = _generate_all(fetch_date)
    elif choice == GENERATE_ROP_VOP_STATEMENT:
        _generate_rop_vop_statement()
    else:
        generated_obliks = _generate_oblik(choice, fetch_date)

    # Ці питання - після будь-якого пункту меню, навіть якщо генерація не вдалась.
    # Немає книг addons - звіряти нема з чим: замість питання лише жовта
    # підказка (рішення користувача).
    if not addon_files():
        print_yellow(_NO_ADDONS_NOTE)
    elif ask_yes_no("Здійснити звірку з addons?", default=False):
        _choose_and_check_addon_mismatches(generated_obliks, fetch_date)
    if ask_yes_no(f"Відкрити {OUTPUT_DIR}?", default=False):
        # Як і _open_if_confirmed: "Так" завершує скрипт (рішення користувача).
        open_folder(OUTPUT_DIR)
        sys.exit(0)
    if ask_yes_no("Зберегти resources та output в іншій папці?", default=False):
        _backup_resources_and_output()


if __name__ == "__main__":
    main()
