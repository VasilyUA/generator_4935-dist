# Усе, що запитується у користувача та зчитується з файлів перед генерацією,
# зібрано тут в одному місці — в тому самому порядку, в якому воно відбувається.
from dataclasses import dataclass, field
from datetime import date, datetime, time

from InquirerPy.prompts.list import ListPrompt

from utils.logging_utils import print_yellow, print_green, print_purple
from utils.excel_reader import (
    read_datafile, read_optional_datafile, PERSONEL_LIST_FALLBACK_SHEET_NAMES, TVO_LIST_FALLBACK_SHEET_NAMES,
    read_optional_pridani_sheet, read_previous_day_values, resolve_sheet_name, find_file_with_any_extension,
)
from utils.validation import validated_ksp, validate_battalion_commander_exists
from utils.folder_picker import pick_folder, pick_file
from utils.prompts import ask_yes_no as _ask_yes_no
from sync.constants_sync import sync_document_numbers_from_folder, sync_brigade_document_numbers_from_folder
from sync.changes_folder import prepare_changes_files, prompt_grounds_folders_for_changes
from sync.change_styles import apply_change_styles
from sync.signal_bchs import SignalFetchError, fetch_bchs_for_days
from content.bchs_tasks import collect_tasks
from content.br_flags import always_in_br
from content.entry_exit import EXIT, pib_key, plan_movements, recipient_rule
from content.oblik_columns import set_row_value, write_tasks
from utils.column_names import TASK_COLUMN_NAME
from utils.xlsx_patch import XlsxPatchError
from content.money_report_helpers import get_date_columns, _is_not_paid_value
from run_mode_prompt import (
    ask_run_mode as _ask_run_mode,
    RUN_MODE_ALL,
    RUN_MODE_BR_ONLY,
    RUN_MODE_REPORT_ONLY,
    RUN_MODE_COMMANDER_REPORT_ONLY,
    RUN_MODE_CHANGES_ONLY,
    RUN_MODE_CHECK_ACCOUNTING,
    RUN_MODE_TIMETABLE_ONLY,
    RUN_MODE_VERIFY_REPORT_ONLY,
    RUN_MODE_CHECK_REPORT_LOG_WAR,
    RUN_MODE_CHECK_REPORT_PERIODS,
)
from checker_accounting.report_log_war_checker import (
    LOG_WAR_LOGIC_OLD, LOG_WAR_LOGIC_NEW, LOG_WAR_LOGIC_MIXED,
)
from constants import (
    KSP_CITY,
    KSP_COORDINATES,
    PERSONEL_LIST_COLUMNS_LETTERS,
    TVO_LIST_SHEET_NAME,
    TVO_LIST_COLUMNS_LETTERS,
    PERSONEL_LIST_FILE_NAME,
    PERSONEL_LIST_SHEET_NAME,
    PRIDANI_SHEET_NAME,
    NUMBER_OF_DOCUMENTS_BRS_EVERY_WEEK,
    NUMBER_OF_DOCUMENTS_BRS_SAVE,
    NUMBER_OF_DOCUMENTS_BRS_EVERY_DAY,
    NUMBER_OF_DOCUMENTS_BRS_ENTRY_EXIT,
    ENTRY_EXIT_STATUSES,
    ENTRY_EXIT_RECIPIENTS,
    HIGHER_COMMANDER_TITLE,
    COMMANDER_TITLE,
    INFORMATION_UNIT_DIR,
    BCHS_SIGNAL_GROUP_NAME,
    BCHS_KEEP_FILE_NAME,
    SEQUENCE,
    SETTINGS_FILE_NAME,
    MONTH,
    YEAR,
)

# Режими, де НЕ генеруються бойові розпорядження (тож не питаємо КСП, номери БАТ/БЗ тощо).
_REPORT_ONLY_MODES = (RUN_MODE_REPORT_ONLY, RUN_MODE_COMMANDER_REPORT_ONLY, RUN_MODE_CHANGES_ONLY)

# Режими, чий вихідний документ може містити розділ "Прошу внести зміни..." за
# попередні місяці (RUN_MODE_ALL/RUN_MODE_REPORT_ONLY - додається в кінець звичайного
# рапорту; RUN_MODE_CHANGES_ONLY - єдиний вміст окремого документа) - лише для них
# має сенс шукати/зчитувати resources/changes.
_CHANGES_CAPABLE_MODES = (RUN_MODE_ALL, RUN_MODE_REPORT_ONLY, RUN_MODE_CHANGES_ONLY)

# Режими, що генерують БР (process_generate_br.py) - лише для них має сенс
# питати "чи додати приданий особовий склад (аркуш ПРИДАНІ) у БР" (money-звіти
# НЕ отримують ці рядки взагалі, незалежно від відповіді - підтверджено
# користувачем).
_BR_CAPABLE_MODES = (RUN_MODE_ALL, RUN_MODE_BR_ONLY)


@dataclass
class GeneratorInputs:
    column_names_personel: list
    rows_with_data: list
    rows_with_tvo_data: list
    rows_with_pridani_sheet_data: list
    city: str
    coordinates: str
    should_open_output: bool
    run_mode: str
    changes_file_pairs: list
    timetable_report_path: str = ""
    verify_report_path: str = ""
    verify_basis_folder: str = ""
    log_war_report_path: str = ""
    log_war_folder_path: str = ""
    periods_report_path: str = ""
    log_war_logic_mode: str = LOG_WAR_LOGIC_NEW
    # БР "вхід вихід" (generators/generate_documents_br_entry_exit.py): чи
    # генерувати їх і значення останнього дня попереднього місяця
    # ({pib_key(ПІБ): значення}, для БР за цей день).
    entry_exit: bool = False
    previous_day_values: dict = field(default_factory=dict)


def _ask_entry_exit(run_mode):
    """Чи будуть БР "вхід вихід" (переміщення на позиції 100/70/170 і з них) -
    питається перед питанням про папку з номерами документів, лише в режимах з
    БР. Ні - усе як і раніше."""
    if run_mode not in _BR_CAPABLE_MODES:
        return False
    return _ask_yes_no("Чи будуть бойові розпорядження на вхід/вихід?", False)


def _sync_document_numbers_if_requested(run_mode, entry_exit=False):
    """1. Чи синхронізувати номери БАТ/БЗ (і, якщо будуть БР "вхід вихід", -
    їхні номери: файли "№N вхід вихід дд.мм.рррр") з папки з документами (і
    записати їх у книгу налаштувань resources/НАЛАШТУВАННЯ.xlsx).

    Пропускається, якщо обрано лише один з рапортів (_REPORT_ONLY_MODES) - номери
    БАТ/БЗ там не запитуються."""
    if run_mode in _REPORT_ONLY_MODES:
        return

    question = ("Зчитати обрану папку з документами (для номерів БАТ / БЗ / вхід-вихід)?" if entry_exit
                else "Зчитати обрану папку з документами (для номерів БАТ / БЗ)?")
    if not _ask_yes_no(question, False):
        return

    chosen_folder = pick_folder("Оберіть папку з документами")
    if not chosen_folder:
        print_yellow("Папку не обрано — синхронізація номерів пропущена.")
        return

    # Знімок ключів ДО синхронізації - записуються в книгу лише дні, які вже були
    # в ній (нові дати з папки - лише в пам'яті й жовтим повідомленням).
    original_day_keys = list(NUMBER_OF_DOCUMENTS_BRS_EVERY_DAY.keys())
    original_week_keys = list(NUMBER_OF_DOCUMENTS_BRS_EVERY_WEEK.keys())
    original_save_keys = list(NUMBER_OF_DOCUMENTS_BRS_SAVE.keys())
    entry_exit_arguments = {}
    if entry_exit:
        entry_exit_arguments = {
            "number_of_documents_brs_entry_exit": NUMBER_OF_DOCUMENTS_BRS_ENTRY_EXIT,
            "original_entry_exit_keys": list(NUMBER_OF_DOCUMENTS_BRS_ENTRY_EXIT.keys()),
        }
    sync_document_numbers_from_folder(
        chosen_folder, SETTINGS_FILE_NAME,
        NUMBER_OF_DOCUMENTS_BRS_EVERY_DAY, original_day_keys,
        NUMBER_OF_DOCUMENTS_BRS_EVERY_WEEK, original_week_keys,
        NUMBER_OF_DOCUMENTS_BRS_SAVE, original_save_keys,
        **entry_exit_arguments,
    )


def _sync_brigade_document_numbers_if_requested(run_mode):
    """2. Чи синхронізувати номери БРГ (окреме питання й окрема папка від номерів
    БАТ/БЗ вище - підтверджено користувачем: реальні документи БРГ надходять
    ЗАПАКОВАНИМИ у .zip, а не звичайними .docx/.pdf з номером у назві файлу, тож
    і сканування, і сама папка - інші).

    Пропускається лише для _REPORT_ONLY_MODES. Записує в книгу налаштувань одразу,
    без окремого підтвердження (підтверджено користувачем: зайве питання лише
    плутає - людина, для якої зроблено весь цей інструмент, не програміст)."""
    if run_mode in _REPORT_ONLY_MODES:
        return

    if not _ask_yes_no("Зчитати обрану папку з документами (для номерів БРГ)?", False):
        return

    chosen_folder = pick_folder("Оберіть папку з документами (.zip) для номерів БРГ")
    if not chosen_folder:
        print_yellow("Папку не обрано — синхронізація номерів БРГ пропущена.")
        return

    day_keys = list(NUMBER_OF_DOCUMENTS_BRS_EVERY_DAY.keys())
    save_keys = list(NUMBER_OF_DOCUMENTS_BRS_SAVE.keys())
    sync_brigade_document_numbers_from_folder(
        chosen_folder, SETTINGS_FILE_NAME,
        NUMBER_OF_DOCUMENTS_BRS_EVERY_DAY, day_keys,
        NUMBER_OF_DOCUMENTS_BRS_SAVE, save_keys,
    )


def _write_error_text(error):
    if isinstance(error, PermissionError):
        return "файл відкритий в Excel? Закрийте його й запустіть програму ще раз"
    return str(error)


def _oblik_path():
    return find_file_with_any_extension(PERSONEL_LIST_FILE_NAME)


def _personel_sheet_name():
    """Аркуш табеля, який прочитав read_datafile (для запису в нього)."""
    return resolve_sheet_name(PERSONEL_LIST_FILE_NAME, PERSONEL_LIST_SHEET_NAME, PERSONEL_LIST_FALLBACK_SHEET_NAMES)


def _stays_on_positions(row, value):
    """Людина зі списку "Завжди в БР" у день статусу невиплати лишається на
    позиціях (content/br_flags.py) - як і для самих БР "вхід вихід"."""
    return _is_not_paid_value(value) and always_in_br(row)


def _read_previous_day_values(with_pridani):
    """{pib_key(ПІБ): значення} останнього дня попереднього місяця з табеля (і
    з аркуша ПРИДАНІ, якщо приданих додано в БР) - для БР "вхід вихід" за цей день."""
    values = read_previous_day_values(
        PERSONEL_LIST_FILE_NAME, PERSONEL_LIST_SHEET_NAME, MONTH, YEAR,
        extra_fallback_sheet_names=PERSONEL_LIST_FALLBACK_SHEET_NAMES,
    )
    if with_pridani:
        values = {**read_previous_day_values(PERSONEL_LIST_FILE_NAME, PRIDANI_SHEET_NAME, MONTH, YEAR), **values}
    if not values:
        print_yellow("БР «вхід вихід»: в ОБЛІК.xlsx немає колонки останнього дня попереднього місяця - переміщення "
                     "в перший день місяця не оформлюються.")
    return {pib_key(pib): value for pib, value in values.items()}


def _bchs_days(rows, column_names, previous_values, today=None):
    """Дні, за які потрібні БЧС: кожен день входу чи переміщення на позиції (БЧС
    дня, коли людина вже там) і останній день місяця (сьогодні, якщо місяць ще
    триває) - звідти завдання тих, хто на позиціях наприкінці. Майбутні дні
    відкидаються."""
    today = today or date.today()
    date_columns = get_date_columns(column_names)
    if not date_columns:
        return []
    by_date, _unknown = plan_movements(rows, date_columns, previous_values, ENTRY_EXIT_STATUSES,
                                       HIGHER_COMMANDER_TITLE, stays_on_positions=_stays_on_positions)
    days = {movement.next_date for movements in by_date.values() for movement in movements
            if movement.kind != EXIT}
    last = max(date_columns)
    days.add(last if last.date() <= today else datetime.combine(today, time()))
    return sorted(day for day in days if day.date() <= today)


def _update_tasks_from_signal_if_requested(rows_by_sheet, column_names, previous_values):
    """Питання "Оновити завдання в ОБЛІК.xlsx з БЧС групи Signal?": БЧС за дні
    _bchs_days (теки resources/information_unit/дд.мм.рррр) -> колонка
    TASK_COLUMN_NAME ОБЛІК.xlsx одразу після ПІБ (content/oblik_columns.py:
    немає - вставляється; заповнена клітинка змінюється, лише коли в БЧС є
    завдання). З цієї колонки БР "вхід вихід" бере завдання. Signal чи запис
    недоступні - жовте повідомлення, генерація триває із завданнями, що вже є."""
    if not _ask_yes_no("Оновити завдання в ОБЛІК.xlsx з БЧС групи Signal (для БР «вхід вихід»)?", True):
        return
    days = _bchs_days([row for rows in rows_by_sheet.values() for row in rows], column_names, previous_values)
    if not days:
        return
    unchanged = "Завдання в ОБЛІК.xlsx не оновлено - беруться ті, що вже є."
    try:
        saved = fetch_bchs_for_days(days, INFORMATION_UNIT_DIR, BCHS_SIGNAL_GROUP_NAME, SEQUENCE)
    except SignalFetchError as error:
        print_yellow(f"БЧС з Signal не отримано: {error} {unchanged}")
        return
    except Exception as error:
        print_yellow(f"БЧС з Signal не отримано ({error!r}). {unchanged}")
        return
    print_green(f"БЧС з Signal: отримано {sum(len(names) for names in saved.values())} файлів за {len(saved)} днів.")
    empty = [day.strftime("%d.%m.%Y") for day, names in saved.items() if not names]
    if empty:
        print_purple("БЧС з Signal: за ці дні файлів у групі немає: " + ", ".join(empty) + ".")
    tasks = collect_tasks(INFORMATION_UNIT_DIR, days, BCHS_KEEP_FILE_NAME)
    if not tasks:
        print_yellow("У файлах БЧС немає завдань (колонка «Бойове завдання яке виконує військовослужбовець» аркуша "
                     f"«БЧС»). {unchanged}")
        return
    try:
        # Підрозділи без БЧС (штаб, управління ... - таблиця "Кому ставиться
        # завдання") і начальник штабу: завдання в ОБЛІК.xlsx вписують вручну.
        manual = {pib_key(row.get("ПІБ")) for rows in rows_by_sheet.values() for row in rows
                  if not recipient_rule(row, ENTRY_EXIT_RECIPIENTS, COMMANDER_TITLE)["from_bchs"]}
        updates = write_tasks(_oblik_path(), list(rows_by_sheet), tasks, manual)
    except (OSError, XlsxPatchError) as error:
        print_yellow(f"Завдання не записано в ОБЛІК.xlsx ({_write_error_text(error)}). БР «вхід вихід» бере ті, "
                     "що вже є в ньому.")
        return
    for update in updates:
        for row in rows_by_sheet.get(update.sheet, []):
            key = pib_key(row.get("ПІБ"))
            if key in update.changed:
                set_row_value(row, TASK_COLUMN_NAME, update.changed[key] or None)
        where = f"аркуш «{update.sheet}», колонка {update.letter}"
        if update.at_end:
            print_yellow(f"Колонку «{TASK_COLUMN_NAME}» не вдалось вставити в ОБЛІК.xlsx після ПІБ ({update.reason}) - "
                         f"її дописано в кінець ({where}).")
        elif update.created:
            print_green(f"В ОБЛІК.xlsx після ПІБ додано колонку «{TASK_COLUMN_NAME}» ({where}).")
        cleared = sum(1 for task in update.changed.values() if not task)
        print_green(f"ОБЛІК.xlsx ({where}): завдання з БЧС оновлено в {len(update.changed) - cleared} клітинках"
                    + (f", очищено {cleared} (у БЧС порожньо)." if cleared else "."))


def _prepare_changes_if_requested(run_mode):
    """2. Пошук/звірка resources/changes (для розділу "Прошу внести зміни..." за
    попередні місяці) + підстави для кожного такого місяця - лише для режимів, чий
    вихідний документ дійсно може містити цей розділ (_CHANGES_CAPABLE_MODES).

    RUN_MODE_CHANGES_ONLY - сам вибір ЦЬОГО режиму в "Що згенерувати?" вже є "згодою"
    користувача, окремого питання тут не задається. RUN_MODE_ALL/RUN_MODE_REPORT_ONLY -
    розділ лише ДОДАЄТЬСЯ до звичайного рапорту, тож перед пошуком resources/changes
    задається окреме питання: "Ні" - рапорт генерується без розділу змін узагалі (як
    і раніше, до появи цієї функції); "Так" - далі пошук пар + питання підстав за
    кожен елігібельний місяць, як завжди."""
    if run_mode not in _CHANGES_CAPABLE_MODES:
        return []

    if run_mode != RUN_MODE_CHANGES_ONLY and not _ask_yes_no(
        "Чи потрібно вказувати в рапорті зміни до наказу за попередні місяці?", False,
    ):
        return []

    changes_file_pairs = prepare_changes_files("resources")
    if changes_file_pairs:
        prompt_grounds_folders_for_changes(changes_file_pairs)
        # Стиль кожної людини зі змінами ("як у звичайному рапорті" чи "зміни до
        # наказу") - автоматично чи як обрано (колонка «Стиль» у changes_MM_ОБЛІК.xlsx).
        apply_change_styles(changes_file_pairs)
    return changes_file_pairs


def gather_inputs(run_mode=None):
    """Збирає всі вхідні дані для генерації в порядку, в якому вони запитуються:

    run_mode - якщо вже відомий (index.py питає його ЩЕ до імпорту цього
    модуля/constants.py через run_mode_prompt.ask_run_mode() - див. коментар
    там про MODES_WITHOUT_CONSTANTS_PROMPTS), передається сюди готовим, і
    "Що зробити?" ВДРУГЕ не питається. None (типово, напр. виклик із тестів) -
    питається тут, як і раніше.
    1. що саме генерувати (звірка обліку / розпорядження / рапорт на підлеглих /
       рапорт на поправки в наказі / рапорт на командира-ТВО / табель обліку
       робочого часу / все разом);
    2. чи будуть БР "вхід вихід" (лише _BR_CAPABLE_MODES) і синхронізація номерів
       БАТ/БЗ (з "Так" - і номерів "вхід вихід") з папки з документами (опційно,
       пропускається для _REPORT_ONLY_MODES); з "Так" після читання ОБЛІК.xlsx -
       значення останнього дня попереднього місяця й (питання) завдання з БЧС
       групи Signal у колонку завдань ОБЛІК.xlsx;
    3. resources/changes (опційно, лише для _CHANGES_CAPABLE_MODES) - звірка prev/actual
       пар + підстави за кожен такий місяць;
    4. дані особового складу та ТВО, а також аркуш "ПРИДАНІ" У САМОМУ ОБЛІК.xlsx
       (constants.PRIDANI_SHEET_NAME; колишній окремий файл ПРИДАНІ.xlsx більше
       не читається) - якщо такого аркуша немає, просто немає приданого
       особового складу, без жодного питання; якщо є І обраний режим генерує БР
       (_BR_CAPABLE_MODES) - окреме питання "чи додати" (за замовчуванням - ні);
    5. населений пункт і координати КСП - з книги налаштувань, аркуш "Загальні" (пропускається для
       _REPORT_ONLY_MODES - там не використовуються);
    6. чи відкривати папку output після генерації (пропускається для _REPORT_ONLY_MODES -
       там замість цього одразу відкривається сам згенерований файл рапорту).

    RUN_MODE_CHECK_ACCOUNTING - зовсім окремий інструмент (звіряє resources/check/*.xlsx,
    жодним чином не пов'язаний з ОБЛІК.xlsx/БР), тож нічого з іншого тут
    навіть не запитується і не зчитується - одразу повертаємось із порожніми/типовими
    значеннями для решти полів.

    RUN_MODE_TIMETABLE_ONLY - так само зовсім окремий інструмент: табель будується
    ЦІЛКОМ з обраного користувачем готового рапорту (.docx з resources, діалог
    вибору файлу), а НЕ з ОБЛІК.xlsx - тож ОБЛІК.xlsx/ТВО тут узагалі
    не зчитуються (підтверджено користувачем - табель не повинен показувати нікого,
    кого немає в самому рапорті, навіть якщо ОБЛІК.xlsx каже інакше).

    RUN_MODE_VERIFY_REPORT_ONLY - так само окремий інструмент (обраний рапорт
    .docx через діалог вибору файлу), але, на відміну від табеля, ЦЕЙ інструмент
    САМ читає ОБЛІК.xlsx (checker_accounting.report_checker) - для звірки, а не
    для генерації - тож тут ОБЛІК.xlsx НЕ пропускається. Додатково (опційно,
    окреме питання "так/ні") можна вказати папку OUTPUT - тоді звірка ще й
    перевіряє посилання "БР"/"ЖБД" у колонці "Підстава для виплати" рапорту:
    чи існує відповідний файл у цій папці і чи згадане в ньому ПІБ людини.

    RUN_MODE_CHECK_REPORT_LOG_WAR - так само окремий інструмент: обраний рапорт
    .docx (діалог вибору файлу) + обрана папка з журналами бойових дій (ЖБД,
    по одному .docx на день - діалог вибору папки, вручну щоразу, без
    фіксованого шляху) - checker_accounting.report_log_war_checker перевіряє,
    чи ДІЙСНО підтверджено участь кожної людини за КОЖЕН день її періоду в
    наративі ЖБД (пункт "5. Рішення командира..." сьогодні -> пункт "6.
    Відомості про виконання..." -> "Хід виконання спланованих завдань" завтра),
    а не лише що якийсь файл існує.

    RUN_MODE_CHECK_REPORT_PERIODS - так само окремий інструмент, але
    НАЙЛЕГШИЙ із трьох: обраний рапорт .docx перевіряється САМ НА СЕБЕ (чи
    "ПЕРІОД" кожного рядка дає стільки днів, скільки написано в "ДНІ") - без
    ОБЛІК.xlsx чи будь-якого іншого зовнішнього джерела взагалі (підтверджено
    користувачем: для швидкої перевірки самого рапорту, коли звірка з
    ОБЛІК.xlsx чи ЖБД - зайва)."""
    if run_mode is None:
        run_mode = _ask_run_mode()

    if run_mode == RUN_MODE_CHECK_ACCOUNTING:
        return GeneratorInputs(
            column_names_personel=[], rows_with_data=[], rows_with_tvo_data=[],
            rows_with_pridani_sheet_data=[], city="", coordinates="", should_open_output=False, run_mode=run_mode,
            changes_file_pairs=[],
        )

    if run_mode == RUN_MODE_TIMETABLE_ONLY:
        report_path = pick_file("Оберіть файл рапорту ДВ (.docx) для табеля", initial_dir="resources")
        if not report_path:
            print_yellow("Файл рапорту не обрано - табель не сформовано.")
        return GeneratorInputs(
            column_names_personel=[], rows_with_data=[], rows_with_tvo_data=[],
            rows_with_pridani_sheet_data=[], city="", coordinates="", should_open_output=False, run_mode=run_mode,
            changes_file_pairs=[], timetable_report_path=report_path,
        )

    if run_mode == RUN_MODE_CHECK_REPORT_PERIODS:
        # На відміну від RUN_MODE_VERIFY_REPORT_ONLY - НЕ читає ОБЛІК.xlsx
        # взагалі (підтверджено користувачем: окремий легкий інструмент,
        # лише сам рапорт, без звірки з жодним зовнішнім джерелом).
        report_path = pick_file("Оберіть файл рапорту (.docx) для перевірки періодів/днів", initial_dir="resources")
        if not report_path:
            print_yellow("Файл рапорту не обрано - перевірку не виконано.")
        return GeneratorInputs(
            column_names_personel=[], rows_with_data=[], rows_with_tvo_data=[],
            rows_with_pridani_sheet_data=[], city="", coordinates="", should_open_output=False, run_mode=run_mode,
            changes_file_pairs=[], periods_report_path=report_path,
        )

    if run_mode == RUN_MODE_VERIFY_REPORT_ONLY:
        report_path = pick_file("Оберіть файл рапорту (.docx) для звірки з ОБЛІК.xlsx", initial_dir="resources")
        if not report_path:
            print_yellow("Файл рапорту не обрано - звірку не виконано.")

        basis_folder = ""
        if report_path and _ask_yes_no("Перевірити підстави БР/ЖБД витягів у папці OUTPUT (існування файлу + чи згадане там ПІБ)?", False):
            basis_folder = pick_folder("Оберіть папку OUTPUT для перевірки підстав БР/ЖБД", initial_dir="output")
            if not basis_folder:
                print_yellow("Папку не обрано - перевірку підстав БР/ЖБД пропущено.")

        return GeneratorInputs(
            column_names_personel=[], rows_with_data=[], rows_with_tvo_data=[],
            rows_with_pridani_sheet_data=[], city="", coordinates="", should_open_output=False, run_mode=run_mode,
            changes_file_pairs=[], verify_report_path=report_path, verify_basis_folder=basis_folder,
        )

    if run_mode == RUN_MODE_CHECK_REPORT_LOG_WAR:
        # Пояснення ПЕРЕД самими діалогами вибору (підтверджено користувачем:
        # людина, що не знає цього інструменту, не розуміла, який саме файл і
        # яку папку від неї хочуть і навіщо).
        print_green(
            "Перевірка рапорту та ЖБД: звіряє вже готовий рапорт на додаткову винагороду "
            "з журналами бойових дій - для КОЖНОЇ людини перевіряє, чи підтверджено її "
            "участь у ЖБД за КОЖЕН день, зазначений у рапорті. Спочатку - файл самого "
            "рапорту (.docx), потім - папка з файлами ЖБД ЗА ТОЙ САМИЙ місяць."
        )
        report_path = pick_file("Крок 1/3: оберіть файл рапорту (.docx) для перевірки з ЖБД", initial_dir="resources")
        if not report_path:
            print_yellow("Файл рапорту не обрано - перевірку не виконано.")

        log_war_folder = ""
        if report_path:
            log_war_folder = pick_folder(
                "Крок 2/3: оберіть папку з документами ЖБД (по одному .docx на день, за той самий місяць)",
                initial_dir="resources",
            )
            if not log_war_folder:
                print_yellow("Папку з ЖБД не обрано - перевірку не виконано.")

        logic_mode = LOG_WAR_LOGIC_NEW
        if report_path and log_war_folder:
            logic_mode = ListPrompt(
                message="Крок 3/3: за якою методикою перевіряти покриття днів у ЖБД?",
                choices=[
                    {
                        "name": "Нова - кожен день окремо: пункт 5 цього дня + пункт 6 наступного (рекомендую)",
                        "value": LOG_WAR_LOGIC_NEW,
                    },
                    {
                        "name": "Стара - лише вхід/вихід періоду (пункт 5 за день до + пункт 6 в день входу/виходу)",
                        "value": LOG_WAR_LOGIC_OLD,
                    },
                    {
                        "name": "Змішана - стара методика до автоматично визначеної межі стилю ЖБД, далі нова",
                        "value": LOG_WAR_LOGIC_MIXED,
                    },
                ],
                default=LOG_WAR_LOGIC_NEW,
            ).execute()

        return GeneratorInputs(
            column_names_personel=[], rows_with_data=[], rows_with_tvo_data=[],
            rows_with_pridani_sheet_data=[], city="", coordinates="", should_open_output=False, run_mode=run_mode,
            changes_file_pairs=[], log_war_report_path=report_path, log_war_folder_path=log_war_folder,
            log_war_logic_mode=logic_mode,
        )

    entry_exit = _ask_entry_exit(run_mode)
    _sync_document_numbers_if_requested(run_mode, entry_exit)
    _sync_brigade_document_numbers_if_requested(run_mode)
    changes_file_pairs = _prepare_changes_if_requested(run_mode)

    rows_with_data = read_datafile(
        PERSONEL_LIST_FILE_NAME, PERSONEL_LIST_SHEET_NAME, PERSONEL_LIST_COLUMNS_LETTERS,
        extra_fallback_sheet_names=PERSONEL_LIST_FALLBACK_SHEET_NAMES,
    )
    validate_battalion_commander_exists(rows_with_data.get("rows", []), PERSONEL_LIST_FILE_NAME)

    # В/сл, хто пішов у СЗЧ ПРОТЯГОМ поточного місяця (на відміну від СЗЧ, що
    # триває з попереднього місяця - можливе повернення) - БІЛЬШЕ не
    # прибирається тут: process_generate_br.py й generate_report_for_get_money.py/
    # generate_report_for_commander_money.py тепер застосовують ЦЕ ПРАВИЛО
    # ОКРЕМО, по-різному (БР - повне виключення рядка; рапорт на додаткову
    # винагороду - лише порожнить дні ПОЗА "СЗЧ", щоб людина й далі з'являлась
    # у "NOT_PAID" - підтверджено користувачем: див. docstring-коментарі
    # _exclude_by_szch_started_this_month/_blank_non_szch_days_for_szch_started_this_month,
    # content/money_report_helpers.py). rows_with_data тут лишається ПОВНИМ.

    # sheet_can_be_missing=True — файл, збережений сусіднім проєктом generator_timesheet
    # (яке про ТВО не знає взагалі), не матиме аркуша "ТВО" - це так само означає
    # "немає ТВО" (порожній список), як і аркуш "ТВО" без жодного рядка (див.
    # utils.excel_reader.read_optional_datafile). extra_fallback_sheet_names -
    # окремого аркуша "ТВО" вже немає (підтверджено користувачем): таблицю
    # Start/End/ПОСАДА/ПІБ/ТВО тепер ведуть прямо в аркуші поточного місяця
    # (напр. "СЕРПЕНЬ") - TVO_LIST_FALLBACK_SHEET_NAMES (лише назви місяців,
    # без "Табель" - див. коментар там) дозволяє знайти її й там, коли самого
    # аркуша "ТВО" немає.
    rows_with_tvo_data = read_optional_datafile(
        PERSONEL_LIST_FILE_NAME, TVO_LIST_SHEET_NAME, TVO_LIST_COLUMNS_LETTERS, sheet_can_be_missing=True,
        extra_fallback_sheet_names=TVO_LIST_FALLBACK_SHEET_NAMES,
    )

    # Аркуш "ПРИДАНІ" У САМОМУ ОБЛІК.xlsx (constants.PRIDANI_SHEET_NAME) - СВОЯ
    # структура (НЕ Табель-подібна - реальний файл підтвердив: "ПОСАДА" немає
    # взагалі, "ПІБ" не на 4-й позиції тощо), колонки шукаються за назвою - див.
    # docstring read_optional_pridani_sheet. Опційний: якщо такого аркуша немає
    # у файлі (чи в ньому немає потрібних колонок/дат обраного місяця) -
    # повертається порожній список, без жодної помилки і БЕЗ жодного питання
    # (питати нема про що).
    #
    # Питання "чи додати" задається ЛИШЕ якщо в аркуші дійсно Є люди з даними
    # за обраний місяць І обраний режим генерує БР (_BR_CAPABLE_MODES) -
    # підтверджено користувачем: для решти режимів (лише рапорт тощо) приданий
    # особовий склад однаково НІКУДИ не потрапляє (money-звіти не отримують ці
    # рядки взагалі), тож питання було б безглуздим.
    pridani_rows = read_optional_pridani_sheet(PERSONEL_LIST_FILE_NAME, PRIDANI_SHEET_NAME, MONTH, YEAR)
    rows_with_pridani_sheet_data = []
    if pridani_rows and run_mode in _BR_CAPABLE_MODES:
        if _ask_yes_no('Додати приданий особовий склад (аркуш "ПРИДАНІ") у бойові розпорядження?', False):
            rows_with_pridani_sheet_data = pridani_rows

    previous_day_values = {}
    if entry_exit:
        # Завдання з БЧС групи Signal - у колонку ОБЛІК.xlsx (content/oblik_columns.py);
        # рядки в пам'яті оновлюються разом з файлом.
        rows_by_sheet = {_personel_sheet_name(): rows_with_data.get("rows", [])}
        if rows_with_pridani_sheet_data:
            rows_by_sheet[PRIDANI_SHEET_NAME] = rows_with_pridani_sheet_data
        previous_day_values = _read_previous_day_values(bool(rows_with_pridani_sheet_data))
        _update_tasks_from_signal_if_requested(rows_by_sheet, rows_with_data.get("columns", []), previous_day_values)

    # КСП - з книги налаштувань (аркуш "Загальні"), без питань у терміналі.
    city, coordinates = ("", "") if run_mode in _REPORT_ONLY_MODES else validated_ksp(KSP_CITY, KSP_COORDINATES)

    should_open_output = (
        False if run_mode in _REPORT_ONLY_MODES
        else _ask_yes_no("Відкрити папку output після завершення генерації?", False)
    )

    return GeneratorInputs(
        column_names_personel=rows_with_data.get("columns", []),
        rows_with_data=rows_with_data.get("rows", []),
        rows_with_tvo_data=rows_with_tvo_data,
        rows_with_pridani_sheet_data=rows_with_pridani_sheet_data,
        city=city,
        coordinates=coordinates,
        should_open_output=should_open_output,
        run_mode=run_mode,
        changes_file_pairs=changes_file_pairs,
        entry_exit=entry_exit,
        previous_day_values=previous_day_values,
    )
