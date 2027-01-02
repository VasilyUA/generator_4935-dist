import os
from datetime import datetime
from dateutil.relativedelta import relativedelta
from InquirerPy.prompts.input import InputPrompt
from InquirerPy.prompts.list import ListPrompt

from utils import project_settings
from utils.column_names import TASK_COLUMN_NAME, column_names_of, collect_column_basis_names
from utils.date_utils import year_of_month
from utils.settings_book import SETTINGS_FILE_NAME as _SETTINGS_BASENAME
# detect_personel_list_columns_letters імпортується ЛОКАЛЬНО, нижче, у місці
# виклику - utils.excel_reader сам читає OPTIONAL_PERSONEL_COLUMN_NAMES звідси
# (constants.py), тож імпорт цієї функції тут, нагорі файлу, створив би
# циклічний імпорт (цей модуль ще не встиг би визначити свої константи, коли
# сам довантажується ЧЕРЕЗ utils.excel_reader).

FILE_LOG = 'output/errors.xlsx'
PERSONEL_LIST_FILE_NAME = os.path.join("resources", "ОБЛІК.xlsx")
PERSONEL_LIST_SHEET_NAME = 'ТРАВЕНЬ'
# ТВО - у книзі налаштувань (аркуш "Доведення", колонка "ТВО" таблиці "Хто
# ознайомлюється" - content/officials.py), а не в аркуші "ТВО" ОБЛІК.xlsx.
# Аркуш "ПРИДАНІ" У САМОМУ ОБЛІК.xlsx (Табель-подібна структура: ПІДРОЗДІЛ/
# ПОСАДА/ЗВАННЯ/ПІБ + дні місяця з тими ж значеннями 30/70/100/170 тощо) -
# єдине джерело приданого особового складу (колишній окремий файл
# resources/ПРИДАНІ.xlsx більше не читається - підтверджено користувачем). Ці
# люди мають потрапляти в БР документи й
# витяги з ЖБД (як звичайний особовий склад - process_generate_br.py), АЛЕ НЕ
# в рапорт на додаткову винагороду - підтверджено користувачем. Опційний -
# якщо аркуша немає у файлі, просто немає жодного приданого особового складу
# (utils.excel_reader.detect_optional_sheet_columns_letters).
PRIDANI_SHEET_NAME = 'ПРИДАНІ'
# Колонки з файлу "ОБЛІК.xlsx", а саме: ПІДРОЗДІЛ, ПОСАДА, звання фактичне, ПІБ, дати з 01 та по кінець місяця.
# Початкове значення до автоматичного визначення (нижче) - саме воно завжди й лишається
# чинним: якщо для обраного місяця не вдалось знайти жодної колонки з датою, скрипт
# одразу зупиняється (а не мовчки читає щось цим списком під невірний місяць), тож це
# значення ніколи фактично не використовується як "робочий" запасний варіант - лише
# заповнене з запасом (4 фіксовані + 31 день) про всяк випадок.
PERSONEL_LIST_COLUMNS_LETTERS = ['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H', 'I', 'J', 'K', 'L', 'M', 'N', 'O', 'P', 'Q', 'R', 'S', 'T', 'U', 'V', 'W', 'X', 'Y', 'Z', 'AA', 'AB', 'AC', 'AD', 'AE', 'AF', 'AG', 'AH', 'AI']

# Усе, що налаштовується під батальйон і місяць (назви, номери документів,
# підстави, пункти й категорії рапорту, тексти БР і рапортів), - у книзі Excel
# resources/НАЛАШТУВАННЯ.xlsx, а не тут: код оновлюється з дзеркала через
# "git reset --hard" (scripts/common.ps1), і правка в цьому файлі зникла б при
# наступному запуску START.bat, а resources/ git не чіпає. utils/project_settings.py
# читає книгу й будує з неї ті самі структури, що колись були записані прямо тут
# (NUMBER_OF_DOCUMENTS_BRS_*, MONEY_REPORT_CATEGORIES ...), тож решта коду їх не
# розрізняє. Колишні resources/data.json і значення цього файлу при першому
# запуску переносяться в книгу самі (utils/settings_migration.py). Шлях до книги
# абсолютний (від теки цього файлу) - не залежить від поточної теки.
_PROJECT_DIR = os.path.dirname(os.path.abspath(__file__))
SETTINGS_FILE_NAME = os.path.join(_PROJECT_DIR, "resources", _SETTINGS_BASENAME)
LEGACY_DATA_FILE_NAME = os.path.join(_PROJECT_DIR, "resources", "data.json")
_SETTINGS = project_settings.load_settings(SETTINGS_FILE_NAME, LEGACY_DATA_FILE_NAME, _PROJECT_DIR)
# Підстави без кінця діють, доки в книзі не впишуть "Кінець" (рішення користувача
# 26.12.2026), а не "по сьогодні": інакше журнал ЖБД з 27.12 закінчувався б
# раніше, ніж почався, і витяги за дні наперед лишались би без його номера.
_FROM_SETTINGS = project_settings.build_constants_or_exit(_SETTINGS, project_settings.OPEN_END, SETTINGS_FILE_NAME)

SHORT_UNIT_BATTALION = _FROM_SETTINGS.SHORT_UNIT_BATTALION
SHORT_UNIT_BRIGADE = _FROM_SETTINGS.SHORT_UNIT_BRIGADE
FULL_UNIT_BUT = _FROM_SETTINGS.FULL_UNIT_BUT
FULL_MILITARY_UNIT = _FROM_SETTINGS.FULL_MILITARY_UNIT


SUPPORTED_EXTENSIONS = ['.xlsx', '.xlsm', '.xls']
# "ДАТА ЗНИКНЕННЯ"/"ДАТА В СТАТУС СПЕЦКОНТИНГЕНТУ" - дата, з якої людину внесено
# в статус "100_СПЕЦКОНТИНГЕНТ" (полон/зниклий безвісти/заручник) - потрібна
# ЛИШЕ для цього пункту (checker_accounting.report_checker,
# generators.generate_report_for_get_money), решта пунктів її ігнорують.
#
# "ПІДСТАВИ СПЕЦКОНТИНГЕНТУ"/"ПІДСТАВИ ВПБП"/"ПІДСТАВИ БПШП"/"ПІДСТАВИ 10К"/
# "ПІДСТАВИ ДЛЯ НЕ ВИПЛАТИ" - кожна з них вказана в колонці "Колонка підстав"
# своєї категорії (чи пункту) книги налаштувань - поле "column_basis_from_tracking"
# MONEY_REPORT_CATEGORIES/COMMANDER_MONEY_REPORT_CATEGORIES (підтверджено користувачем: раніше кілька
# статусів помилково ділили ОДНУ й ту саму колонку "ПІДСТАВИ"). КОЖНА названа
# категорія ОБОВ'ЯЗКОВО має це поле - None, якщо своєї колонки немає (рішення
# користувача: жодної прихованої, спільної "загальної" колонки для категорій
# без власної більше немає - порожнє поле видно в самому об'єкті, а не
# замовчується пропуском ключа). Те саме написання МОЖЕ повторюватись у кількох
# різних категорій/пунктів (рішення користувача) - напр. "ПІДСТАВИ ДЛЯ НЕ
# ВИПЛАТИ" одразу в кількох категоріях пункту невиплати. Повний
# перелік назв колонок, які читаються з файлу, - OPTIONAL_PERSONEL_COLUMN_NAMES,
# визначений нижче, після обох словників категорій (щоб не переписувати його
# вручну).

# Деякі режими (напр. "Перевірка рапорту та ЖБД" - run_mode_prompt.
# MODES_WITHOUT_CONSTANTS_PROMPTS) самі визначають потрібні дати з обраного
# файлу/папки і НІДЕ не використовують MONTH - index.py ставить цей прапорець
# (env, ДО імпорту цього файлу) саме для них, підтверджено користувачем:
# питання місяця було геть не по темі обраного інструменту.
_SKIP_INTERACTIVE_PROMPTS = os.environ.get("SKIP_CONSTANTS_INTERACTIVE_PROMPTS") == "1"

# місяць
_today = datetime.now()
_current_month = _today.strftime("%m")
_previous_month = (_today - relativedelta(months=1)).strftime("%m")

if _SKIP_INTERACTIVE_PROMPTS:
    MONTH = _current_month
else:
    _month_choice = ListPrompt(
            message="Введіть номер місяця за яким здійснюється генерація на приклад 01:",
            choices=[
                {"name": f"Поточний місяць ({_current_month}.{year_of_month(_current_month, _today)})",
                 "value": _current_month},
                {"name": f"Попередній місяць ({_previous_month}.{year_of_month(_previous_month, _today)})",
                 "value": _previous_month},
                {"name": "Ввести вручну", "value": None},
            ],
            default=_current_month,
        ).execute()

    MONTH = _month_choice if _month_choice is not None else InputPrompt(
            message="Введіть номер місяця (напр. 01):",
            validate=lambda x: x.isdigit() and len(x) == 2,
            invalid_message="❌ Має бути двозначне число!"
        ).execute()
# Рік - обраного місяця, а не сьогоднішній: у січні "Попередній місяць" - грудень минулого року.
YEAR = str(year_of_month(MONTH, _today))
DATA = f'{MONTH}.{YEAR}'

# Номери документів за днями місяця (аркуш "Номери документів" книги
# налаштувань) - ключі "дд.мм.рррр" обраного вище місяця; рядок "попередній" -
# останній день попереднього місяця. Питання
# "Зчитати обрану папку з документами?" заповнює їх і записує назад у книгу
# (sync/constants_sync.py).
# - NUMBER_OF_DOCUMENTS_BRS_EVERY_DAY: {'бат', 'брг', 'general_br_bat'} - для загального бойового розпорядження щоденні;
# - NUMBER_OF_DOCUMENTS_BRS_EVERY_WEEK: {'бат', 'посилання_брг', 'посилання_бат'} - бойові розпорядження (щотижневі "ЗАВДАННЯ");
# - NUMBER_OF_DOCUMENTS_BRS_SAVE: {'бз_бат', 'бз_брг'} - розпорядження з безпеки застосування військ (бат/брг).
NUMBER_OF_DOCUMENTS_BRS_EVERY_DAY, NUMBER_OF_DOCUMENTS_BRS_EVERY_WEEK, NUMBER_OF_DOCUMENTS_BRS_SAVE = (
    project_settings.build_number_dicts(_SETTINGS["numbers"], int(MONTH), int(YEAR))
)
# - NUMBER_OF_DOCUMENTS_BRS_ENTRY_EXIT: {'бат'} - бойові розпорядження "вхід вихід"
#   (переміщення особового складу на позиції й з позицій, колонка "Вхід/вихід бат №").
NUMBER_OF_DOCUMENTS_BRS_ENTRY_EXIT = project_settings.build_entry_exit_number_dict(_SETTINGS["numbers"], int(MONTH), int(YEAR))

# Тексти рапорту на додаткову винагороду (аркуші "Тексти рапорту" і "Тексти пунктів").
MONEY_REPORT_STATIC = _FROM_SETTINGS.MONEY_REPORT_STATIC

# Хто погоджує рапорт (аркуш "Погодження"): [{"position", "rank", "name"}, ...]
# у порядку блоків "ПОГОДЖЕНО:" на останній сторінці рапорту
# (generators/report_approvals.py). Порожньо - сторінки погодження немає.
REPORT_APPROVALS = _FROM_SETTINGS.REPORT_APPROVALS

# Підстави - таблиці "ЖБД", "БН", "Підстави вищого штабу" й "Інші підстави"
# аркуша "Підстави" книги налаштувань, записи {"start", "end", "lines"[, "id"]}.
# ЖБД батальйону (таблиця "ЖБД", група "ЖБД")
MONEY_REPORT_GENERAL_REFERENCES_LOG_WAR = _FROM_SETTINGS.MONEY_REPORT_GENERAL_REFERENCES_LOG_WAR

# БН батальйону (таблиця "БН", група "БН")
MONEY_REPORT_GENERAL_REFERENCES_BN = _FROM_SETTINGS.MONEY_REPORT_GENERAL_REFERENCES_BN

# Загальні підстави які надає бригада: {група: [записи]} - рядки аркуша
# "Підстави вищого штабу"; звірка рапорту з файлами їх не перевіряє
# (checker_accounting/report_checker.py).
BR_HIGHT_UNIT = _FROM_SETTINGS.BR_HIGHT_UNIT

# Бригадні накази за якими здійснилась оплата для зміни в наказі (таблиця "Накази виплат")
MONEY_REPORT_CHANGES_ORDER_REFERENCES = _FROM_SETTINGS.MONEY_REPORT_CHANGES_ORDER_REFERENCES

# Пункти рапорту (аркуш "Пункти рапорту" книги налаштувань: рядок "весь пункт" і під ним категорії):
# {пункт: {"general": [записи підстав для всіх категорій пункту],
#          ["column_basis_from_tracking": колонка підстав, спільна для пункту,]
#          категорія: {"grounds", "use_brs", "use_brs_from_selected_folder",
#                      "exclude_general", "default", "generate_br",
#                      "include_to_report", "required_basis",
#                      "column_basis_from_tracking"}}}
# Пункт - число (категорія виплати в колонках дат ОБЛІК.xlsx) або назва
# ("NOT_PAID", "100_ВПБП" ...). Порядок пунктів і категорій - як у книзі:
# перший збіг статусу перемагає (resolve_status_category).
MONEY_REPORT_CATEGORIES = _FROM_SETTINGS.MONEY_REPORT_CATEGORIES

# Статус невиплати не враховується, якщо в місяці в людини є й "підтверджуючий"
# статус: {статус: {підтверджуючі статуси}} - таблиця "Винятки невиплати" книги
# налаштувань (початкове значення й пояснення - utils/project_settings.py).
NOT_PAID_IGNORED_WHEN_CONFIRMED_BY = _FROM_SETTINGS.NOT_PAID_IGNORED_WHEN_CONFIRMED_BY

# ПІБ людей, які мають бути в усіх БР і в дні статусу невиплати (Задув ...), коли
# вони на позиціях - таблиця "Завжди в БР" книги налаштувань (content/br_flags.py).
ALWAYS_IN_BR = _FROM_SETTINGS.ALWAYS_IN_BR

# Аркуш доведення в кінці кожного БР (крім витягів): хто ознайомлюється
# [{"short", "position", "rank", "pib", "tvo"}] (tvo: True - ТВО, False - ТВО
# вимкнено, None - штатний), тексти аркуша й ліхтарика - аркуш "Доведення"
# книги налаштувань (formatting/acquaintance_sheet.py, content/officials.py).
ACQUAINTANCE_PEOPLE = _FROM_SETTINGS.ACQUAINTANCE_PEOPLE
# Значення клітинки дня ОБЛІК.xlsx, при яких штатний на посаді (у РВЗ); інакше
# діє його ТВО - таблиця "Коли діє ТВО" (content/officials.py).
TVO_PRESENT_STATUSES = _FROM_SETTINGS.TVO_PRESENT_STATUSES
ACQUAINTANCE_TEXTS = _FROM_SETTINGS.ACQUAINTANCE_TEXTS
LANTERN_TEXTS = _FROM_SETTINGS.LANTERN_TEXTS

# Та сама структура, що й MONEY_REPORT_CATEGORIES вище (ті самі точки/назви категорій -
# _build_categories працює з обома однаково), але ОКРЕМА й незалежно редагована (аркуш
# "Пункти рапорту командира") - підстави для рапорту на
# командира/ТВО (generate_report_for_commander_money.py) можуть відрізнятись від тих, що
# застосовуються до підлеглих у головному рапорті, тож зміна одного не повинна впливати на
# інший.
COMMANDER_MONEY_REPORT_CATEGORIES = _FROM_SETTINGS.COMMANDER_MONEY_REPORT_CATEGORIES

# Назви колонок, які detect_personel_list_columns_letters читає з ОБЛІК.xlsx ЗА ЗАГОЛОВКОМ.
# Будується з усіх column_basis_from_tracking, дописаних у категоріях
# MONEY_REPORT_CATEGORIES/COMMANDER_MONEY_REPORT_CATEGORIES вище (collect_column_basis_names,
# utils/column_names.py) - тож досить дописати назву колонки в "Колонка підстав" потрібної
# категорії книги налаштувань, без ще одного реєстру тут.
# TASK_COLUMN_NAME - завдання людини з БЧС для БР "вхід вихід" (content/oblik_columns.py).
OPTIONAL_PERSONEL_COLUMN_NAMES = tuple(dict.fromkeys(
    collect_column_basis_names(MONEY_REPORT_CATEGORIES)
    + collect_column_basis_names(COMMANDER_MONEY_REPORT_CATEGORIES)
    + column_names_of(("ДАТА ЗНИКНЕННЯ", "ДАТА В СТАТУС СПЕЦКОНТИНГЕНТУ", TASK_COLUMN_NAME))
))

# Директорія для збереження вихідних документів
OUTPUT_DIR = 'output'   
OUTPUT_DIR_BR = 'output/br'
OUTPUT_DIR_BR_SAVE = 'output/br_save'
OUTPUT_DIR_EXTRACT_BR = 'output/extractbr'
OUTPUT_DIR_COMBAT_LOG_EXTRACT_WAR = 'output/logwar'

# Етапи ("1 етап", "2 етап", ...): програма завжди працює з resources/ і output/
# проєкту, а наприкінці запуску index.py пропонує зберегти їх копію в наступну
# папку етапу (sync/stage_folder.py).


# Автоматично перевизначаємо PERSONEL_LIST_COLUMNS_LETTERS на основі реальних колонок
# у файлі ОБЛІК.xlsx (ПІДРОЗДІЛ, ПОСАДА, звання фактичне, ПІБ + дати обраного місяця),
# щоб не тримати список літер вручну. Якщо для обраного місяця немає жодної колонки з
# датою (напр. за поточний місяць ще не почали вести облік) - НЕ продовжуємо мовчки з
# резервним списком вище (це могло б непомітно зчитати чужі дані під невірним місяцем,
# а СТАТУС/БР/рапорт далі так само орієнтуються на MONTH/YEAR) - натомість одразу
# зупиняємось із чіткою підказкою перезапустити скрипт і обрати місяць, за який дані
# в файлі дійсно є (напр. "Попередній місяць").
#
# Для режимів із _SKIP_INTERACTIVE_PROMPTS (напр. "Перевірка рапорту та ЖБД")
# ЦЕ ОБЧИСЛЕННЯ теж пропускається (не лише самі питання вище) - PERSONEL_LIST_
# COLUMNS_LETTERS для них ніде не використовується (ОБЛІК.xlsx вони взагалі не
# читають), тож MONTH тут не обов'язково відповідає реальним даним файлу -
# інакше довелось би зупинятись (SystemExit) через МІСЯЦЬ, який цьому
# інструменту геть не потрібен (виявлено користувачем на реальному запуску).
if not _SKIP_INTERACTIVE_PROMPTS:
    try:
        from utils.excel_reader import detect_personel_list_columns_letters
        PERSONEL_LIST_COLUMNS_LETTERS = detect_personel_list_columns_letters(
            PERSONEL_LIST_FILE_NAME, PERSONEL_LIST_SHEET_NAME, MONTH, YEAR
        )
    except Exception as _detect_error:
        raise SystemExit(
            f"❌ Не вдалося автоматично визначити колонки {PERSONEL_LIST_FILE_NAME} за {MONTH}.{YEAR} ({_detect_error}). "
            f"Перезапустіть скрипт і оберіть місяць, за який в файлі дійсно є дані (напр. 'Попередній місяць')."
        ) from _detect_error

# Посади (аркуш "Загальні" книги налаштувань) - точно як у колонці ПОСАДА ОБЛІК.xlsx.
HIGHER_COMMANDER_TITLE = _FROM_SETTINGS.HIGHER_COMMANDER_TITLE
COMMANDER_TITLE = _FROM_SETTINGS.COMMANDER_TITLE

# Відмінки для посад
COMMANDER_POSITIONS = {
    "Командир взводу": {
        "родовий": "Командира взводу",
        "давальний": "Командиру взводу"
    },
    "Командир роти": {
        "родовий": "Командира роти",
        "давальний": "Командиру роти"
    },
    "Командир батареї": {
        "родовий": "Командира батареї",
        "давальний": "Командиру батареї"
    },
    "Начальник медичного пункту": {
        "родовий": "Начальника медичного пункту",
        "давальний": "Начальнику медичного пункту"
    },
    "Командир батальйону": {
        "родовий": "Командира батальйону",
        "давальний": "Командиру батальйону"
    },
    "Начальник штабу-заступник командира батальйону": {
        "родовий": "Начальника штабу-заступника командира батальйону",
        "давальний": "Начальнику штабу-заступнику командира батальйону"
    },
    "Офіцер": {
        "родовий": "Офіцера",
        "давальний": "Офіцеру"
    }
}

# Адресати БР після "КОМАНДИРУ ..." (аркуш "Загальні", SEQUENCE_HIGHER_COMMANDER).
SEQUENCE_HIGHER_COMMANDER = _FROM_SETTINGS.SEQUENCE_HIGHER_COMMANDER

# Населений пункт і координати КСП для БР (аркуш "Загальні" - колись питання в
# терміналі); порожні - перевіряє utils.validation.validated_ksp, коли генеруються БР.
KSP_CITY = _FROM_SETTINGS.KSP_CITY
KSP_COORDINATES = _FROM_SETTINGS.KSP_COORDINATES

# Назви рот/взводів/батарей тощо разом з текстами їхніх завдань у БР і витягу з
# ЖБД - таблиці "Підрозділи" й "Тексти підрозділів" книги налаштувань, щоб
# перейменування чи додавання підрозділу відбувалось РІВНО в одному місці.
# SEQUENCE - підрозділи з "У переліку підрозділів" = Так; PARAGRAPH_MAP/
# PARAGRAPH_MAP_FOR_EXTRACT - {ключ підрозділу (без пробілів, нижній регістр):
# текст} (utils/project_settings.py::section_key). Позиції в текстах - написами
# ({РОП}, {ПВ} ...): назви, чинні на дату документа, підставляє
# content/text_variants.py (daily_paragraphs, tasks_on).
SEQUENCE = _FROM_SETTINGS.SEQUENCE
PARAGRAPH_MAP = _FROM_SETTINGS.PARAGRAPH_MAP
PARAGRAPH_MAP_FOR_EXTRACT = _FROM_SETTINGS.PARAGRAPH_MAP_FOR_EXTRACT
# Ті самі абзаци за варіантами (колонка "Варіант"): {номер варіанта: {ключ: текст}};
# PARAGRAPH_MAP - варіант 1, обраний у терміналі - content/text_variants.py.
PARAGRAPH_MAP_VARIANTS = _FROM_SETTINGS.PARAGRAPH_MAP_VARIANTS
PARAGRAPH_MAP_FOR_EXTRACT_VARIANTS = _FROM_SETTINGS.PARAGRAPH_MAP_FOR_EXTRACT_VARIANTS
# {ключ підрозділу: категорія рапорту} - колонка "Категорія в рапорті" таблиці
# "Підрозділи": усі люди такого підрозділу в рапорті мають цю категорію,
# незалежно від колонки СТАТУС (content/money_report_helpers.py::resolve_status_category).
SUBDIVISION_REPORT_CATEGORIES = _FROM_SETTINGS.SUBDIVISION_REPORT_CATEGORIES

# Тексти щотижневого бойового розпорядження "ЗАВДАННЯ" (таблиці "Тексти ЗАВДАННЯ"
# і "Варіанти ЗАВДАННЯ" аркуша "БР і ЗАВДАННЯ") - content/br_task_order_text.py.
BR_TASK_ORDER_TEXTS = _FROM_SETTINGS.BR_TASK_ORDER_TEXTS
TASK_ORDER_VARIANTS = _FROM_SETTINGS.TASK_ORDER_VARIANTS

# Позиції підрозділів (аркуш "Позиції"): кожна назва кожної позиції окремо -
# [{"subdivisions", "type", "name", "start", "end"}, ...], start і end - перший і
# останній день назви (date, включно; None - без межі).
POSITIONS = _FROM_SETTINGS.POSITIONS

# БР "вхід вихід" (переміщення особового складу на позиції й з позицій) - аркуш
# "Вхід і вихід" книги налаштувань: тексти {параметр: текст}, місця {"100"/"70"/
# "170"/"інший статус": {"from", "to"}} і статуси виходу {статус: {"br_text",
# "extract_text", "entry"}} - content/entry_exit.py.
ENTRY_EXIT_TEXTS = _FROM_SETTINGS.ENTRY_EXIT_TEXTS
ENTRY_EXIT_PLACES = _FROM_SETTINGS.ENTRY_EXIT_PLACES
ENTRY_EXIT_STATUSES = _FROM_SETTINGS.ENTRY_EXIT_STATUSES
# Кому ставиться завдання (таблиця "Кому ставиться завдання"): {section_key(підрозділ):
# {"addressee", "direct", "from_bchs"}}; решта підрозділів - "Командиру <підрозділ>", завдання з БЧС.
ENTRY_EXIT_RECIPIENTS = _FROM_SETTINGS.ENTRY_EXIT_RECIPIENTS
# Файли БЧС підрозділів (завдання людини для БР "вхід вихід"): група Signal, з
# якої їх завантажувати, і файл поза Signal (аркуш "Загальні"). Теки з
# файлами - resources/information_unit/дд.мм.рррр (день входу на позиції).
BCHS_SIGNAL_GROUP_NAME = _FROM_SETTINGS.BCHS_SIGNAL_GROUP_NAME
BCHS_KEEP_FILE_NAME = _FROM_SETTINGS.BCHS_KEEP_FILE_NAME
INFORMATION_UNIT_DIR = os.path.join(_PROJECT_DIR, "resources", "information_unit")

# Ключі - ті самі, що й у PARAGRAPH_MAP; складена секція кількох підрозділів
# ("підрозділ1, підрозділ2") - кортеж ('підрозділ1', 'підрозділ2'), а не рядок
# (generate_content_br_general/generate_content_br перевіряють належність
# ПІДРОЗДІЛ через "s in k", де k - кортеж саме для такої секції).
# Підрозділ, що є лише в іншому варіанті, - після підрозділів варіанта 1.
SECTION_LISTS = {
    (tuple(key.split(", ")) if ", " in key else key): []
    for key in dict.fromkeys([*PARAGRAPH_MAP, *(key for texts in PARAGRAPH_MAP_VARIANTS.values() for key in texts)])
}
