"""Книга налаштувань generator_br_and_report_for_money (resources/НАЛАШТУВАННЯ.xlsx).

Усе, що користувач налаштовує під свій батальйон і місяць (назви, номери БР,
підстави, пункти й категорії рапорту, тексти документів), - у цій книзі, а не
в constants.py чи data.json (чому - див. utils/settings_book.py).

- read_settings: книга -> словник налаштувань (аркуш-таблиця - список рядків);
- build_constants/build_number_dicts: з цього словника - ТІ САМІ структури,
  що колись жили в constants.py (NUMBER_OF_DOCUMENTS_BRS_*,
  MONEY_REPORT_CATEGORIES, BR_HIGHT_UNIT ...), тож решта коду працює з ними як
  і раніше;
- write_settings: словник -> нова книга (зразок, перенесення колишніх
  constants.py/data.json - utils/settings_migration.py);
- write_number_fields/write_numbers_workbook/read_numbers_workbook: номери
  документів, які програма сама зчитує з папки з документами, - назад у книгу
  (колись - прямо в рядки constants.py) чи в окрему книгу лише з номерами.

Словник налаштувань не залежить від того, як дані розкладено по аркушах:
номери трьох видів документів - один аркуш, а в словнику - три таблиці;
підстави - чотири таблиці (ЖБД, БН, вищого штабу, інші), а в словнику - один
список; пункт і його категорії - один блок таблиці, а в словнику - "points" і
"categories".

Аркушів у книзі кілька, на більшості - кілька таблиць одна під одною, кожна
зі смугою "■ назва" (settings_book.write_sections). Назви таблиць - колишні
назви аркушів (*_SHEET нижче), тож книга, де кожна таблиця мала власний аркуш,
читається так само, а при першому запуску один раз переписується в теперішній
вигляд (_upgrade_layout).

Без залежностей від constants.py: його імпортує сам constants.py."""
import calendar
import os
import re
import shutil
import tempfile
from collections import Counter
from dataclasses import replace
from datetime import date, timedelta
from types import SimpleNamespace

from utils import settings_book as sb
from utils.date_utils import to_date
from utils.logging_utils import print_green, print_yellow

# Аркуші книги.
NUMBERS_SHEET = "Номери документів"  # аркуш з однією таблицею (його пише й зчитування папки з документами)
REFERENCES_BOOK_SHEET = "Підстави"
POINTS_BOOK_SHEET = "Пункти рапорту"
TEXTS_BOOK_SHEET = "Тексти рапорту"
TASKS_BOOK_SHEET = "БР і ЗАВДАННЯ"
POSITIONS_BOOK_SHEET = "Позиції"
ACQUAINTANCE_BOOK_SHEET = "Доведення"
GENERAL_BOOK_SHEET = "Загальні"
APPROVALS_BOOK_SHEET = "Погодження"
ENTRY_EXIT_BOOK_SHEET = "Вхід і вихід"

# Таблиці (смуга "■ назва" на своєму аркуші - PLACE).
GENERAL_SHEET = "Загальні"
POSITIONS_SHEET = "Позиції підрозділів"
ACQUAINTANCE_PEOPLE_SHEET = "Хто ознайомлюється"
ACQUAINTANCE_TEXTS_SHEET = "Аркуш доведення"
LANTERN_SHEET = "Ліхтарик"
TVO_SHEET = "Коли діє ТВО"
LOG_WAR_SHEET = "ЖБД"
BN_SHEET = "БН"
HIGHER_REFERENCES_SHEET = "Підстави вищого штабу"
OTHER_REFERENCES_SHEET = "Інші підстави"
CHANGES_SHEET = "Накази виплат"
POINTS_SHEET = "Рапорт на особовий склад"
COMMANDER_POINTS_SHEET = "Рапорт командира/ТВО"
NOT_PAID_EXCEPTIONS_SHEET = "Винятки невиплати"
SECTION_TEXTS_SHEET = "Тексти пунктів"
REPORT_TEXTS_SHEET = "Загальні тексти рапорту"
SUBDIVISIONS_SHEET = "Підрозділи"
SUBDIVISION_TEXTS_SHEET = "Тексти підрозділів"
TASK_TEXTS_SHEET = "Тексти ЗАВДАННЯ"
TASK_VARIANTS_SHEET = "Варіанти ЗАВДАННЯ"
ALWAYS_IN_BR_SHEET = "Завжди в БР"
APPROVALS_SHEET = "Погодження рапорту"
ENTRY_EXIT_TEXTS_SHEET = "Тексти вхід/вихід"
ENTRY_EXIT_PLACES_SHEET = "Місця"
ENTRY_EXIT_STATUSES_SHEET = "Статуси"
ENTRY_EXIT_RECIPIENTS_SHEET = "Кому ставиться завдання"

# Таблиця -> аркуш, на якому вона лежить.
PLACE = {
    LOG_WAR_SHEET: REFERENCES_BOOK_SHEET,
    BN_SHEET: REFERENCES_BOOK_SHEET,
    HIGHER_REFERENCES_SHEET: REFERENCES_BOOK_SHEET,
    OTHER_REFERENCES_SHEET: REFERENCES_BOOK_SHEET,
    CHANGES_SHEET: REFERENCES_BOOK_SHEET,
    POINTS_SHEET: POINTS_BOOK_SHEET,
    COMMANDER_POINTS_SHEET: POINTS_BOOK_SHEET,
    NOT_PAID_EXCEPTIONS_SHEET: POINTS_BOOK_SHEET,
    SECTION_TEXTS_SHEET: TEXTS_BOOK_SHEET,
    REPORT_TEXTS_SHEET: TEXTS_BOOK_SHEET,
    SUBDIVISION_TEXTS_SHEET: TASKS_BOOK_SHEET,
    TASK_TEXTS_SHEET: TASKS_BOOK_SHEET,
    TASK_VARIANTS_SHEET: TASKS_BOOK_SHEET,
    ALWAYS_IN_BR_SHEET: TASKS_BOOK_SHEET,
    POSITIONS_SHEET: POSITIONS_BOOK_SHEET,
    ACQUAINTANCE_PEOPLE_SHEET: ACQUAINTANCE_BOOK_SHEET,
    TVO_SHEET: ACQUAINTANCE_BOOK_SHEET,
    ACQUAINTANCE_TEXTS_SHEET: ACQUAINTANCE_BOOK_SHEET,
    LANTERN_SHEET: ACQUAINTANCE_BOOK_SHEET,
    GENERAL_SHEET: GENERAL_BOOK_SHEET,
    SUBDIVISIONS_SHEET: GENERAL_BOOK_SHEET,
    APPROVALS_SHEET: APPROVALS_BOOK_SHEET,
    ENTRY_EXIT_TEXTS_SHEET: ENTRY_EXIT_BOOK_SHEET,
    ENTRY_EXIT_PLACES_SHEET: ENTRY_EXIT_BOOK_SHEET,
    ENTRY_EXIT_STATUSES_SHEET: ENTRY_EXIT_BOOK_SHEET,
    ENTRY_EXIT_RECIPIENTS_SHEET: ENTRY_EXIT_BOOK_SHEET,
}
# Таблиці, чий колишній окремий аркуш звався інакше, ніж таблиця тепер.
LEGACY_SHEETS = {
    POINTS_SHEET: "Пункти рапорту",
    COMMANDER_POINTS_SHEET: "Пункти рапорту командира",
    REPORT_TEXTS_SHEET: "Тексти рапорту",
}


def _where(table):
    """(аркуш, таблиця чи None, колишній аркуш) - де в книзі таблиця table (для
    sb.read_rows); аркуш з однією таблицею (номери документів) - (аркуш, None, None)."""
    if table in PLACE:
        return PLACE[table], table, LEGACY_SHEETS.get(table)
    return table, None, None


def _label(table):
    """'Пункти рапорту", таблиця "Рапорт на особовий склад' - для sb.location."""
    return sb.table_label(PLACE[table], table) if table in PLACE else table

# Особливі групи підстав: ЖБД і БН батальйону код використовує й окремо від
# пунктів рапорту (шапка витягу з ЖБД, рапорт змін за минулі місяці), тож у
# кожної - власна таблиця.
LOG_WAR_GROUP = "ЖБД"
BN_GROUP = "БН"

UNIT_KEYS = ("SHORT_UNIT_BATTALION", "SHORT_UNIT_BRIGADE", "FULL_UNIT_BUT", "FULL_MILITARY_UNIT")

GENERAL_SETTINGS = (
    sb.Setting("SHORT_UNIT_BATTALION", label="Батальйон (скорочено)", note='Напр. "0 бат" - у текстах БР, рапортів, ЖБД.'),
    sb.Setting("SHORT_UNIT_BRIGADE", label="Бригада (скорочено)", note='Напр. "00 обр".'),
    sb.Setting("FULL_UNIT_BUT", label="Батальйон (повна назва, родовий відмінок)", note='Напр. "0 батальйону".'),
    sb.Setting("FULL_MILITARY_UNIT", label="Військова частина", note='"військової частини А0000".'),
    sb.Setting("HIGHER_COMMANDER_TITLE", label="Посада командира батальйону",
               note="Точно так, як у колонці ПОСАДА ОБЛІК.xlsx: від його імені пишеться рапорт, він підписує БР."),
    sb.Setting("COMMANDER_TITLE", label="Посада начальника штабу",
               note="Точно так, як у колонці ПОСАДА ОБЛІК.xlsx (другий підпис БР)."),
    sb.Setting("SEQUENCE_HIGHER_COMMANDER", sb.LIST, required=False, label="Адресати БР (заступники)",
               note='Скорочення посад заступників через кому, у цьому порядку - рядок після "КОМАНДИРУ ..." у БР.'),
    # КСП - колись питання в терміналі при кожному запуску з БР; тепер - тут
    # (підтверджено користувачем). Порожньо - лише для запусків без БР
    # (utils.validation.validated_ksp зупиняє генерацію БР з поясненням).
    sb.Setting("KSP_CITY", required=False, label="Населений пункт КСП",
               note="Населений пункт, де КСП батальйону, - як у тексті БР (літери, пробіл, дефіс, апостроф). "
                    "Потрібно для бойових розпоряджень."),
    sb.Setting("KSP_COORDINATES", required=False, label="Координати КСП",
               note='Координати КСП у форматі MGRS, напр. "36T TT 12345 67890". Потрібно для бойових розпоряджень.'),
    # Для БР "вхід вихід": завдання людини береться з файлів БЧС підрозділів
    # (колонка "Бойове завдання яке виконує військовослужбовець").
    sb.Setting("BCHS_SIGNAL_GROUP_NAME", required=False, label="Група Signal з БЧС",
               note="Назва групи Signal, куди підрозділи надсилають файли БЧС. Звідти програма завантажує БЧС за дні "
                    "входу на позиції - для завдання в БР «вхід вихід». Порожньо - файли лише з теки "
                    "resources/information_unit."),
    sb.Setting("BCHS_KEEP_FILE_NAME", required=False, label="Файл БЧС поза Signal",
               note="Назва файлу БЧС, який не надходить через Signal (напр. управління й штаб): лежить у "
                    "resources/information_unit постійно, програма його не видаляє і бере з нього завдання, "
                    "якщо в БЧС підрозділів людини немає."),
)
# Параметри таблиці "Загальні", що з'явились пізніше за книгу: у книгу, де
# їх ще немає, load_settings дописує їх сам, на місці (_add_missing_general_settings).
GENERAL_SETTINGS_ADDED_LATER = ("KSP_CITY", "KSP_COORDINATES", "BCHS_SIGNAL_GROUP_NAME", "BCHS_KEEP_FILE_NAME")

# ---------------------------------------------------------------- номери документів

DAILY = "NUMBER_OF_DOCUMENTS_BRS_EVERY_DAY"
WEEKLY = "NUMBER_OF_DOCUMENTS_BRS_EVERY_WEEK"
SAFETY = "NUMBER_OF_DOCUMENTS_BRS_SAVE"
ENTRY_EXIT = "NUMBER_OF_DOCUMENTS_BRS_ENTRY_EXIT"

DAY_COLUMN = sb.Column(
    "day", "День", sb.DAY, nonempty=True, width=13,
    note='Число місяця 1-31: номери підставляються в місяць, обраний при запуску. Рядок "попередній" - останній '
         "день попереднього місяця. Дні, яких немає в обраному місяці (напр. 31 у листопаді), пропускаються.",
)

_DAILY_GROUP = "Щоденні БР"
_WEEKLY_GROUP = "ЗАВДАННЯ (тижневі)"
_SAFETY_GROUP = "Безпека (БЗ)"
_ENTRY_EXIT_GROUP = "Вхід і вихід"

# Ім'я словника в constants.py -> ((поле запису словника, колонка аркуша
# "Номери документів"), ...). Ключі колонок різні (поле "бат" є і в щоденних
# БР, і в ЗАВДАННЯ), заголовки - ті самі, що й на колишніх окремих аркушах.
NUMBER_TABLES = {
    DAILY: (
        ("бат", sb.Column("daily_bat", "БР бат №", sb.NUMBER_TEXT, width=11, center=True, group=_DAILY_GROUP,
                          note="Номер щоденного бойового розпорядження батальйону (ЩОДЕННА).")),
        ("брг", sb.Column("daily_brg", "БР брг №", sb.NUMBER_TEXT, width=11, center=True, group=_DAILY_GROUP,
                          note="Номер бригадного розпорядження, що продовжує оборону, на цей день.")),
        ("general_br_bat", sb.Column("daily_general", "Загальне БР бат", width=21, group=_DAILY_GROUP,
                                     note='Чинне тижневе ЗАВДАННЯ батальйону: "№ від дд.мм.рррр", напр. "349 від '
                                          '01.10.2026". Під час зчитування папки з документами рахується саме.')),
    ),
    WEEKLY: (
        ("бат", sb.Column("weekly_bat", "ЗАВДАННЯ бат №", sb.NUMBER_TEXT, width=12, center=True, group=_WEEKLY_GROUP,
                          note="Номер тижневого бойового розпорядження (ЗАВДАННЯ), виданого цього дня.")),
        ("посилання_брг", sb.Column("weekly_ref_brg", "Посилання на БР брг", width=21, group=_WEEKLY_GROUP,
                                    note='"№ від дд.мм.рррр", напр. "3071 від 19.08.2026".')),
        ("посилання_бат", sb.Column("weekly_ref_bat", "Посилання на БР бат", width=21, group=_WEEKLY_GROUP,
                                    note='"№ від дд.мм.рррр".')),
    ),
    SAFETY: (
        ("бз_бат", sb.Column("safety_bat", "БЗ бат №", sb.NUMBER_TEXT, width=11, center=True, group=_SAFETY_GROUP,
                             note="Номер розпорядження батальйону з безпеки застосування військ.")),
        ("бз_брг", sb.Column("safety_brg", "БЗ брг №", sb.NUMBER_TEXT, width=11, center=True, group=_SAFETY_GROUP,
                             note="Номер розпорядження бригади з безпеки застосування військ.")),
    ),
    # Колонка з'явилась пізніше за книгу: у старій книзі її немає (номери -
    # порожні), load_settings дописує її туди сам (_add_entry_exit_number_column).
    ENTRY_EXIT: (
        ("бат", sb.Column("entry_exit_bat", "Вхід/вихід бат №", sb.NUMBER_TEXT, required=False, width=12, center=True,
                          group=_ENTRY_EXIT_GROUP,
                          note="Номер бойового розпорядження «вхід вихід» батальйону (переміщення особового складу на "
                               "позиції й з позицій), виданого цього дня. Рядок «попередній» - останній день "
                               "попереднього місяця.")),
    ),
}
NUMBER_COLUMNS = (DAY_COLUMN, *(column for pairs in NUMBER_TABLES.values() for _field, column in pairs))

# Колишні окремі аркуші номерів: книга номерів папки етапу, записана до появи
# спільного аркуша, читається й так (ті самі заголовки колонок). Номерів
# "вхід вихід" тоді ще не було.
LEGACY_NUMBER_SHEETS = {DAILY: "Номери БР щоденні", WEEKLY: "Номери ЗАВДАННЯ", SAFETY: "Номери БЗ"}

# ---------------------------------------------------------------- підстави

_REFERENCE_SHEETS_TEXT = (
    f'таблиці "{LOG_WAR_SHEET}", "{BN_SHEET}", "{HIGHER_REFERENCES_SHEET}", "{OTHER_REFERENCES_SHEET}" '
    f'аркуша "{REFERENCES_BOOK_SHEET}"'
)

# Таблиці аркуша "Підстави" мають спільні колонки аркуша, тож порядок колонок
# у них однаковий: Початок, Кінець, Текст, а далі - Група чи ID.
_DATE_COLUMNS = (
    sb.Column("start", "Початок", sb.DATE, nonempty=True, width=13),
    sb.Column("end", "Кінець", sb.DATE, width=13, note="Порожньо - діє, доки не впишете кінець."),
    sb.Column("lines", "Текст підстави", sb.LINES, nonempty=True, width=72,
              note="Текст підстави так, як він піде в рапорт. Кілька рядків в одній клітинці (Alt+Enter) - кілька підстав."),
)
_ID_COLUMN = sb.Column(
    "id", "ID", required=False, width=10,
    note=f'Необов\'язково. Позначка запису для колонки "Без загальних підстав" таблиць аркуша "{POINTS_BOOK_SHEET}".',
)
_OWN_REFERENCE_COLUMNS = (*_DATE_COLUMNS, _ID_COLUMN)
GROUP_REFERENCE_COLUMNS = (
    *_DATE_COLUMNS,
    sb.Column("group", "Група", nonempty=True, width=22,
              note=f'Назва групи підстав - на неї посилається колонка "Підстави" таблиць аркуша "{POINTS_BOOK_SHEET}". '
                   "Рядки з однаковою групою - записи однієї групи."),
    _ID_COLUMN,
)

# (аркуш, група - None: з колонки "Група", "Вищий штаб").
REFERENCE_SHEETS = (
    (LOG_WAR_SHEET, LOG_WAR_GROUP, False),
    (BN_SHEET, BN_GROUP, False),
    (HIGHER_REFERENCES_SHEET, None, True),
    (OTHER_REFERENCES_SHEET, None, False),
)

CHANGES_COLUMNS = (
    sb.Column("start", "Початок", sb.DATE, nonempty=True, width=13, note="Перший день місяця, за який виплачено цим наказом."),
    sb.Column("end", "Кінець", sb.DATE, width=13, note="Останній день того місяця."),
    sb.Column("lines", "Наказ", sb.LINES, nonempty=True, width=40,
              note='Напр. "№1319 від 07.06.2026" - підставляється в "Прошу внести зміни в наказ ..." за цей місяць.'),
    sb.Column("id", "ID", required=False, width=10),
)

# ---------------------------------------------------------------- пункти й категорії рапорту

# Рядок пункту (у колонці "Категорія"): його "Підстави" й "Колонка підстав"
# діють для всіх категорій пункту.
POINT_ROW_MARKER = "весь пункт"

_POINT_NOTE = (
    "Пункт рапорту: категорія виплати числом (10, 30, 50, 70, 100, 170 - як у колонках дат ОБЛІК.xlsx) "
    f'або назвою (напр. NOT_PAID, 100_ВПБП). Той самий ключ - у таблиці "{SECTION_TEXTS_SHEET}" аркуша "{TEXTS_BOOK_SHEET}". '
    "У рядках категорій можна не повторювати - береться пункт з рядка вище."
)
_POINT_GROUP = "Пункт і категорія"
_GROUNDS_GROUP = "Підстави для виплати"
_BEHAVIOUR_GROUP = "Як обробляти"

POINT_BLOCK_COLUMNS = (
    sb.Column("point", "Пункт", sb.NUMBER_TEXT, width=23, group=_POINT_GROUP, note=_POINT_NOTE),
    sb.Column("category", "Категорія", width=30, wrap=True, group=_POINT_GROUP,
              note=f'"{POINT_ROW_MARKER}" - рядок самого пункту: його підстави діють для всіх категорій. Інакше - статус '
                   'з ОБЛІК.xlsx (колонка СТАТУС), що належить до цієї категорії; кілька написань - через "|", напр. '
                   "Задув.|задув|задут. Перша категорія, під яку підпадає статус, - його категорія. Статуси табеля - "
                   "кодами: перейменування статусу в табелі (аркуш «Статуси» його книги) підхоплюється само."),
    sb.Column("grounds", "Підстави", sb.LIST, width=24, wrap=True, group=_GROUNDS_GROUP,
              note=f"Групи підстав через кому ({_REFERENCE_SHEETS_TEXT}). У рядку "
                   f'"{POINT_ROW_MARKER}" - для всіх категорій пункту (напр. ЖБД, БН), у рядку категорії - лише для неї.'),
    sb.Column("column", "Колонка підстав в ОБЛІК", sb.LIST, width=22, wrap=True, group=_GROUNDS_GROUP,
              note="Колонка ОБЛІК.xlsx з підставами (напр. ПІДСТАВИ 10К). У рядку категорії порожньо - колонка "
                   f'з рядка "{POINT_ROW_MARKER}" (якщо є).'),
    sb.Column("exclude_general", "Без загальних підстав", width=12, center=True, choices=("всі",), group=_GROUNDS_GROUP,
              note=f'Порожньо - підстави рядка "{POINT_ROW_MARKER}" діють і для цієї категорії; "всі" - жодна з них; '
                   "або ID записів підстав через кому - крім цих."),
    sb.Column("use_brs", "Додати ЗАВДАННЯ", sb.BOOL, width=12, group=_GROUNDS_GROUP,
              note=f'Так - додавати в підставу тижневі ЗАВДАННЯ з посиланнями (аркуш "{NUMBERS_SHEET}"). Порожньо - Ні.'),
    sb.Column("use_brs_from_selected_folder", "Додати щоденні БР", sb.BOOL, width=12, group=_GROUNDS_GROUP,
              note=f'Так - додавати в підставу щоденні БР (аркуш "{NUMBERS_SHEET}"), зчитані з папки з документами. '
                   "Порожньо - Ні."),
    sb.Column("required_basis", "Підстава обов'язкова", sb.BOOL, width=13, group=_GROUNDS_GROUP,
              note='Ні - порожня "Підстава для виплати" для цієї категорії не помилка (напр. пункт 10). Порожньо - Так.'),
    sb.Column("default", "За замовчуванням", sb.BOOL, width=17, group=_BEHAVIOUR_GROUP,
              note="Так - категорія для людей пункту, чий статус не підпадає під жодну іншу категорію пункту. "
                   "Порожньо - Ні."),
    sb.Column("generate_br", "Генерувати БР", sb.BOOL, width=12, group=_BEHAVIOUR_GROUP,
              note="Ні - людям цієї категорії БР не генерується (напр. дії на території противника). Порожньо - Так."),
    sb.Column("include_to_report", "Включати в рапорт", sb.BOOL, width=12, group=_BEHAVIOUR_GROUP,
              note="Ні - категорія не потрапляє в рапорт. Порожньо - Так."),
)

# Прапорці категорії та їхні значення для порожньої клітинки.
_CATEGORY_FLAGS = {
    "use_brs": False,
    "use_brs_from_selected_folder": False,
    "required_basis": True,
    "default": False,
    "generate_br": True,
    "include_to_report": True,
}
# Колонки, які в рядку пункту не діють (там вони мають бути порожні).
_CATEGORY_ONLY_KEYS = ("exclude_general", *_CATEGORY_FLAGS)

SECTION_TEXT_COLUMNS = (
    sb.Column("point", "Пункт", sb.NUMBER_TEXT, nonempty=True, width=22, note=_POINT_NOTE),
    sb.Column("report", "Рапорт", width=80, wrap=True,
              note="Текст пункту в рапорті на особовий склад. Написи у фігурних дужках ({start_date_day}, {manth}, {year} ...) програма заміняє сама - не чіпайте їх."),
    sb.Column("commander", "Рапорт командира", width=80, wrap=True, note="Текст того самого пункту в рапорті командира/ТВО."),
)

# Статус невиплати не враховується, якщо в місяці в людини є й "підтверджуючий"
# статус. Початкове значення (ним заповнюється аркуш, коли його ще немає;
# далі - лише книга): реальний випадок, підтверджений користувачем, - "СЗЧ"
# ігнорується, якщо людину виведено в розпорядження ("РОЗП" - те саме, що
# "Розп" у Табелі: регістр не важить, рішення користувача 22.12.2026; не
# розшук). Порядок появи в датах не має значення (СЗЧ, потім РОЗП без
# повернення; СЗЧ, РОЗП і знову СЗЧ на межі місяця).
DEFAULT_NOT_PAID_EXCEPTIONS = ({"status": "СЗЧ", "confirmed_by": ["РОЗП"]},)

NOT_PAID_EXCEPTION_COLUMNS = (
    sb.Column("status", "Статус невиплати", nonempty=True, width=22,
              note="Статус з ОБЛІК.xlsx (як у категоріях пункту NOT_PAID), напр. СЗЧ."),
    sb.Column("confirmed_by", "Не враховувати, якщо в місяці є", sb.LIST, nonempty=True, width=34,
              note="Статуси через кому: якщо хоч один з них є в людини протягом місяця, статус ліворуч для неї не "
                   "враховується. Регістр не важить."),
)


# ---------------------------------------------------------------- підрозділи й тексти БР

# Перелік підрозділів і абзаци їхніх завдань - окремі таблиці: порядок абзаців
# у БР не обов'язково той самий, що й порядок у рядку "КОМАНДИРУ ...", і абзаци
# бувають і для тих, кого в переліку немає (у т.ч. спільний абзац кількох
# підрозділів, напр. "Підрозділ 1, Підрозділ 2").
SUBDIVISION_COLUMNS = (
    sb.Column("name", "Підрозділ", nonempty=True, width=26,
              note='Як у колонці ПІДРОЗДІЛ ОБЛІК.xlsx (напр. "Підрозділ 1"), у тому порядку, у якому підрозділи стоять у рядку "КОМАНДИРУ ..." БР.'),
    # Колонка з'явилась пізніше за книгу: у старій книзі її немає (значення -
    # порожнє), load_settings дописує її туди сам (_add_subdivision_category_column).
    sb.Column("report_category", "Категорія в рапорті", required=False, width=20,
              note="Категорія рапорту для кожної людини цього підрозділу, незалежно від колонки СТАТУС ОБЛІК.xlsx "
                   "(напр. МЕДИК). Порожньо - категорія за статусом."),
)

SUBDIVISION_TEXT_COLUMNS = (
    # Колонка з'явилась пізніше: у книзі без неї (і в порожній клітинці) - варіант 1.
    sb.Column("variant", "Варіант", sb.INT, required=False, width=10,
              note="Номер варіанта абзаців (1, 2, 3 ...). Який варіант брати для ЩОДЕННА, програма питає в терміналі "
                   "перед генерацією БР. Підрозділу без абзацу в обраному варіанті - абзац варіанта 1. Порожньо - 1."),
    sb.Column("name", "Підрозділ", nonempty=True, width=22,
              note='Як у колонці ПІДРОЗДІЛ ОБЛІК.xlsx (напр. "Підрозділ 1"). Кілька підрозділів зі спільним абзацом - через кому (напр. "Підрозділ 1, Підрозділ 2"). '
                   "Порядок рядків варіанта 1 - порядок абзаців у БР."),
    sb.Column("br_text", "Текст у БР", width=75, wrap=True,
              note="Абзац завдання підрозділу в щоденному БР. {battalion}, {unit}, {city}, {coordinates} програма заміняє сама. Порожньо - абзацу немає."),
    sb.Column("extract_text", "Текст у витязі з ЖБД", width=75, wrap=True, note="Той самий абзац у минулому часі - для витягу з ЖБД."),
)

# Люди, які мають бути в усіх БР і в дні статусу невиплати (напр. "Задув", коли
# людина все одно на позиціях) - content/br_flags.py. Таких людей мало, тож це
# список у книзі, а не колонка ОБЛІК.xlsx (рішення користувача).
ALWAYS_IN_BR_COLUMNS = (
    sb.Column("pib", "ПІБ", nonempty=True, width=60, span=2,
              note="ПІБ як у колонці ПІБ ОБЛІК.xlsx (аркуш місяця чи ПРИДАНІ); регістр, апостроф і зайві пробіли не "
                   "важать."),
)

# Позиції підрозділів: у текстах підрозділів {РОП}, {ВОП}, {ПВ} ... - позиції
# підрозділу цього типу (expand_positions), у кожному документі - з назвами,
# чинними на його дату. Рядок - одна позиція, а її колишня й нова назви - поруч
# (рішення користувача 27.12.2026: інакше не видно, що це одна й та сама
# позиція). Крім цих колонок, у таблиці скільки завгодно колонок назв; дата в
# заголовку («Назва з 12.12.2026») - перший день назв під нею
# (_position_names_header). Назви - лише в книзі.
POSITION_COLUMNS = (
    sb.Column("subdivisions", "Підрозділ", sb.LIST, nonempty=True, width=22,
              note="Чий це текст (як у таблиці «Тексти підрозділів»); позиція в текстах кількох підрозділів - через кому, "
                   "напр. «2 рмп, рвп»."),
    sb.Column("type", "Тип позиції", nonempty=True, width=16,
              note="Напр. РОП, ВОП, ПВ, ГБ, ВЗ, СП, ХАБ. У тексті підрозділу {РОП} - усі його позиції цього типу."),
)
# Колонка назв без дати - назви діють з самого початку (так було в книзі, поки в
# позиції була одна назва).
POSITION_NAME_HEADER = "Назва позиції"
# Вільна колонка для наступного перейменування: дату замість "дд.мм.рррр" вписує
# користувач. Зайняв - load_settings дописує нову (_add_next_position_names).
NEXT_POSITION_NAMES_HEADER = "Назва з дд.мм.рррр"
# Напис замість назви: з цього дня позиції немає (так і в таблиці перейменувань
# користувача).
POSITION_REMOVED = "ЗНЯТО"


def _position_names_column(header):
    note = "Без лапок, як має бути в документі (напр. СТАДІОН) - лапки «» програма ставить сама."
    if header != POSITION_NAME_HEADER:
        note = ("Дата в заголовку (замість «дд.мм.рррр») - перший день, коли діють назви під нею. Порожня клітинка - "
                f"назва та сама, що ліворуч; «{POSITION_REMOVED}» - з цього дня позиції немає. " + note)
    return sb.Column(header, header, required=False, width=26, note=note)


# Аркуш доведення в кінці кожного БР (крім витягів, рішення користувача): люди
# з таблиці "Хто ознайомлюється", чия скорочена посада є в шапці цього БР
# (рядок заступників і "КОМАНДИРУ ..."), і ліхтарик під таблицею -
# formatting/acquaintance_sheet.py. Та сама таблиця - і ТВО (колишній аркуш
# "ТВО" ОБЛІК.xlsx): колонка "ТВО" - content/officials.py. Імена й посади -
# лише в книзі.
ACQUAINTANCE_PEOPLE_COLUMNS = (
    sb.Column("short", "Скорочена посада", nonempty=True, width=18,
              note="Як у шапці БР: скорочення заступника з «Адресати БР (заступники)» (напр. ЗКБзО) чи підрозділ з "
                   "таблиці «Підрозділи» (напр. 1 рмп). Людина потрапляє в аркуш доведення БР, у шапці якого вона є."),
    sb.Column("position", "Повна посада", width=40, wrap=True, note='Колонка «Посада» аркуша, напр. "ТВО командира 1 рмп".'),
    sb.Column("rank", "Звання", width=20),
    sb.Column("pib", "ПІБ", width=40),
    sb.Column("tvo", "ТВО", sb.BOOL, required=False, default=None, width=10, center=True,
              note="Порожньо - штатний. Так - ТВО на цю посаду: діє, коли штатного немає, штатний цього дня не в "
                   "РВЗ за ОБЛІК.xlsx (таблиця «Коли діє ТВО» нижче) чи сам ТВО вищої посади; ТВО, що сам не в РВЗ, "
                   "не діє. Штатний сам ТВО вищої посади, а ТВО на його посаду немає - виконує обов'язки обох. Ні - ТВО вимкнено: рядок лишається на наступний раз, але не враховується."),
)
# Колонки таблиці "Хто ознайомлюється" всіх версій - щоб прочитати колишні
# "ТВО з" і "ТВО по" (замість них тепер колонка "ТВО") при оновленні книги.
FORMER_ACQUAINTANCE_PEOPLE_COLUMNS = (
    *ACQUAINTANCE_PEOPLE_COLUMNS,
    sb.Column("tvo_from", "ТВО з", sb.DATE, required=False),
    sb.Column("tvo_to", "ТВО по", sb.DATE, required=False),
)
_AQ_FIELDS = ("{unit} (батальйон і бригада), {battalion}, {brigade}, {number} (номер БР), {date} (дата БР)")
ACQUAINTANCE_TEXT_SETTINGS = (
    sb.Setting("AQ_TITLE", required=False, label="Заголовок", note="Перший рядок аркуша, посередині."),
    sb.Setting("AQ_SUBTITLE", required=False, label="Підзаголовок", note=f"Другий рядок, посередині: {_AQ_FIELDS}."),
    sb.Setting("AQ_HEADER_POSITION", required=False, label="Колонка: посада"),
    sb.Setting("AQ_HEADER_RANK", required=False, label="Колонка: звання"),
    sb.Setting("AQ_HEADER_SIGNATURE", required=False, label="Колонка: підпис"),
    sb.Setting("AQ_HEADER_PIB", required=False, label="Колонка: ПІБ"),
    sb.Setting("AQ_HEADER_DATE", required=False, label="Колонка: дата ознайомлення"),
    sb.Setting("AQ_EMPTY_ROWS", required=False, label="Порожніх рядків", note="Скільки порожніх рядків у кінці таблиці."),
)
DEFAULT_ACQUAINTANCE_TEXTS = {
    "AQ_TITLE": "АРКУШ ДОВЕДЕННЯ",
    "AQ_SUBTITLE": "бойового розпорядження командира {unit}",
    "AQ_HEADER_POSITION": "Посада",
    "AQ_HEADER_RANK": "Військове звання",
    "AQ_HEADER_SIGNATURE": "Підпис",
    "AQ_HEADER_PIB": "П.І.Б",
    "AQ_HEADER_DATE": "Дата ознайомлення",
    "AQ_EMPTY_ROWS": "5",
}
LANTERN_TEXT_SETTINGS = (
    sb.Setting("LANTERN_COPIES", required=False, label="Кількість примірників"),
    sb.Setting("LANTERN_COPY_1", required=False, label="Примірник № 1"),
    sb.Setting("LANTERN_COPY_2", required=False, label="Примірник № 2"),
    sb.Setting("LANTERN_CLAUSE", required=False, label="Пункт ПСІ"),
    sb.Setting("LANTERN_EXECUTED", required=False, label="Хто виконав і надрукував"),
    sb.Setting("LANTERN_POSITION", required=False, label="Посада виконавця"),
    sb.Setting("LANTERN_PERSON", required=False, label="Звання й ім'я виконавця", note='Напр. "лейтенант Іван ПЕТРЕНКО".'),
    sb.Setting("LANTERN_WORKSTATION", required=False, label="АРМ"),
    sb.Setting("LANTERN_DATE", required=False, label="Дата", note="{date} - дата БР."),
)
DEFAULT_LANTERN_TEXTS = {
    "LANTERN_COPIES": "Надруковано в двох примірниках",
    "LANTERN_COPY_1": "Прим. № 1: {battalion}",
    "LANTERN_COPY_2": "Прим. № 2: {brigade}, у справу",
    "LANTERN_CLAUSE": "Пункт 1.2 ПСІ ЗСУ-2025",
    "LANTERN_EXECUTED": "Виконано та надруковано гриф обмеження доступу надав:",
    "LANTERN_POSITION": "Начальник групи планування, заступник начальника штабу {unit}",
    "LANTERN_PERSON": "",
    "LANTERN_WORKSTATION": "Виконано на АРМ № ___",
    "LANTERN_DATE": "{date}",
}
# Коли штатний на посаді (у районі виконання завдань), а коли замість нього діє
# ТВО - content/officials.py.
TVO_TEXT_SETTINGS = (
    sb.Setting("TVO_PRESENT_STATUSES", required=False, label="Штатний у РВЗ, якщо в ОБЛІК",
               note="Значення клітинки дня ОБЛІК.xlsx через кому, при яких штатний на посаді. Будь-яке інше (ВП, ВД, "
                    "ШП, 10 ...) - штатного немає, і діє ТВО цієї посади. Порожня клітинка - штатний на посаді."),
)
DEFAULT_TVO_TEXTS = {"TVO_PRESENT_STATUSES": "100, 70, 170, 30, РВЗ"}

TASK_VARIANT_COLUMNS = (
    sb.Column("variant", "Варіант", sb.INT, nonempty=True, width=10,
              note="Номер варіанта переліку завдань. Який варіант брати, програма питає в терміналі перед генерацією БР "
                   "(«по черзі» - по одному на кожне БР бат). Рядок лише з номером - порожній варіант."),
    sb.Column("title", "Підрозділ", width=40, wrap=True, note='Заголовок завдання, напр. "Підрозділ 1 (оборона РОП «Назва»)".'),
    sb.Column("text", "Завдання", width=75, wrap=True),
)

# Хто погоджує рапорт - сторінка "ПОГОДЖЕНО:" наприкінці рапорту
# (generators/report_approvals.py), блок на рядок у порядку рядків.
APPROVAL_COLUMNS = (
    sb.Column("position", "Посада", nonempty=True, width=70, wrap=True,
              note="Посада так, як друкується в рапорті. Новий рядок у клітинці (Alt+Enter) - новий рядок і в рапорті."),
    sb.Column("rank", "Звання", width=26, note='Напр. "підполковник", "капітан медичної служби".'),
    sb.Column("name", "Ім'я та прізвище", nonempty=True, width=28,
              note='Так, як друкується праворуч від звання: ім\'я, ПРІЗВИЩЕ - напр. "Перший ПЕРШИЙ".'),
)


# Відомі тексти таблиць "Загальні тексти рапорту"/"Тексти ЗАВДАННЯ" - лише
# порядок, назви й пояснення для запису книги. Читаються ці таблиці цілком
# (sb.read_texts): набір параметрів довільний, кожен текст бере вже той код,
# що його друкує.
REPORT_TEXT_SETTINGS = (
    sb.Setting("REPORT_TITLE", required=False, label="Заголовок рапорту", note="Напр. РАПОРТ."),
    sb.Setting("HIGH_COMMANDER", required=False, label="Кому адресовано", note="Праворуч угорі."),
    sb.Setting("START_SECTION", required=False, label="Вступ рапорту", note="Вступний абзац рапорту на особовий склад."),
    sb.Setting("SECTION_INFORMATION", required=False, label="Прохання про включення до наказу",
               note="Підставляються {month}, {year}."),
    sb.Setting("COMMANDER_INTRO", required=False, label="Вступ рапорту командира/ТВО",
               note="Підставляються {rank}, {pib}, {posada}, {month}, {year}."),
    sb.Setting("CHANGES_INTRO", required=False, label="Вступ рапорту змін",
               note='"Прошу внести зміни в наказ ... {order_reference}" - рапорт змін за минулі місяці.'),
    sb.Setting("CHANGES_EXCLUDE_LABEL", required=False, label="Підзаголовок «виключити»",
               note="Виключення пунктів додатка {appendix_number}. Зараз у рапорті змін не друкується - лишено на майбутнє."),
    sb.Setting("CHANGES_ADD_LABEL", required=False, label="Підзаголовок «доповнити»",
               note="Доповнення додатка {appendix_number}."),
    sb.Setting("CHANGES_RESTATE_LABEL", required=False, label="Підзаголовок «нова редакція»",
               note="Пункти додатка {appendix_number}, викладені в новій редакції."),
    sb.Setting("MISSING_COVERAGE_HEADING", required=False, label="Заголовок «відсутні підстави»",
               note="Заголовок переліку відсутніх підстав у рапорті змін."),
)
TASK_TEXT_SETTINGS = (
    sb.Setting("BR_ENEMY_ASSESSMENT_TEXT", required=False, label="Оцінка противника", note="Підставляється {brigade}."),
    sb.Setting("BR_FIRE_SUPPORT_INTRO_TEMPLATE", required=False, label="Вогнева підтримка"),
    sb.Setting("BR_TASK_SECTION_TEMPLATE", required=False, label="Завдання батальйону",
               note="Підставляються {brigade}, {brg_ref}, {unit}, {bat_ref}."),
    sb.Setting("BR_SITUATION_UPDATE_TEMPLATE", required=False, label="Зосередження основних зусиль"),
    sb.Setting("BR_DEFENSE_TASKS_TEXT", required=False, label="Завдання з оборони"),
    sb.Setting("BR_DEFENSE_MEASURES_TEXT", required=False, label="Заходи з оборони"),
)

# ---------------------------------------------------------------- БР "вхід вихід"

# Бойове розпорядження на переміщення особового складу (вхід на позиції 100/70/170
# і вихід з них) і витяг з ЖБД до нього - content/entry_exit.py,
# generators/generate_documents_br_entry_exit.py. Увесь незмінний текст - у
# таблицях аркуша "Вхід і вихід" (рішення користувача): код підставляє лише
# змінне (написи у фігурних дужках). DEFAULT_ENTRY_EXIT_* нижче - лише
# початкове заповнення цього аркуша (у книгу, де його ще немає, load_settings
# дописує його сам); далі тексти беруться тільки з книги.
ENTRY_EXIT_OTHER_PLACE = "інший статус"
ENTRY_EXIT_COMBAT_VALUES = ("100", "70", "170")

_EE_BR_FIELDS = "{unit} (батальйон і бригада), {battalion}, {battalion_full}, {brigade}, {number}, {date}"
_EE_BRIGADE_FIELDS = "{brigade}, {brigade_number} (номер БР бригади на цей день), {previous_date} (день перед БР)"
ENTRY_EXIT_TEXT_SETTINGS = (
    sb.Setting("EE_BR_DOCUMENT", required=False, label="Назва документа (БР)", note="Замість {document} у рядку назви БР."),
    sb.Setting("EE_EXTRACT_DOCUMENT", required=False, label="Назва документа (витяг з БР)",
               note="Замість {document} у рядку назви витягу з БР."),
    sb.Setting("EE_TITLE", required=False, label="Рядок назви",
               note=f"{{document}}, {_EE_BR_FIELDS}, {{city}}, {{coordinates}} (КСП з таблиці «Загальні»)."),
    sb.Setting("EE_POINT_1_HEADING", required=False, label="Пункт 1 - заголовок"),
    sb.Setting("EE_POINT_1_TEXT", required=False, label="Пункт 1 - текст"),
    sb.Setting("EE_POINT_2_HEADING", required=False, label="Пункт 2 - заголовок"),
    sb.Setting("EE_POINT_2_TEXT", required=False, label="Пункт 2 - текст"),
    sb.Setting("EE_POINT_3_HEADING", required=False, label="Бойове завдання батальйону - заголовок",
               note="Порожньо (і заголовок, і текст) - такого пункту в БР немає (рішення користувача: пункти 1, 2, "
                    "далі «3. Бойове завдання підрозділам», «4. Час готовності»). Вписати - пункт буде після пункту 2; "
                    "номери пунктів - у самих заголовках."),
    sb.Setting("EE_POINT_3_TEXT", required=False, label="Бойове завдання батальйону - текст", note=_EE_BRIGADE_FIELDS + "."),
    sb.Setting("EE_POINT_4_HEADING", required=False, label="Бойове завдання підрозділам - заголовок"),
    sb.Setting("EE_POINT_4_INTRO", required=False, label="Бойове завдання підрозділам - вступ",
               note=f"{_EE_BRIGADE_FIELDS}, {{battalion_full}} (батальйон, повна назва в родовому відмінку)."),
    sb.Setting("EE_ENTRY_PARAGRAPH", required=False, label="Абзац входу чи переміщення",
               note="Абзац на кожну людину, яка йде на позиції (100, 70, 170) чи переходить між ними: {addressee} "
                    "(«Командиру» і підрозділ або звертання з таблиці «Кому ставиться завдання», напр. «Начальнику "
                    "штабу»), {subdivision} (підрозділ), {deadline} (час і наступний день), {person} (звання й ПІБ у "
                    "родовому відмінку), {from} і {to} (таблиця «Місця»), {task} (завдання з БЧС)."),
    sb.Setting("EE_EXIT_PARAGRAPH", required=False, label="Абзац виходу",
               note="Абзац на кожну людину, яка виходить з позицій: {addressee}, {subdivision}, {deadline}, {person}, "
                    "{from}, {status_text} («Текст у БР» таблиці «Статуси»)."),
    sb.Setting("EE_DIRECT_ENTRY_PARAGRAPH", required=False, label="Абзац входу - завдання напряму",
               note="Те саме, коли завдання ставиться напряму військовослужбовцю (таблиця «Кому ставиться завдання», "
                    "начальник штабу): {recipient} (звання й ПІБ у давальному відмінку), {deadline}, {from}, {to}, "
                    "{task}."),
    sb.Setting("EE_DIRECT_EXIT_PARAGRAPH", required=False, label="Абзац виходу - завдання напряму",
               note="Вихід з позицій, коли завдання ставиться напряму військовослужбовцю: {recipient}, {deadline}, "
                    "{from}, {status_text}."),
    sb.Setting("EE_ENTRY_TIME", required=False, label="Час - вхід і переміщення",
               note="До котрої години наступного дня людина має бути на позиції: {deadline} = цей час і дата."),
    sb.Setting("EE_EXIT_TIME", required=False, label="Час - вихід", note="До котрої години наступного дня - вихід."),
    sb.Setting("EE_POINT_5_HEADING", required=False, label="Час готовності - заголовок"),
    sb.Setting("EE_POINT_5_TEXT", required=False, label="Час готовності - текст"),
    sb.Setting("EE_LOG_POINT_4_HEADING", required=False, label="ЖБД: пункт 4 - заголовок"),
    sb.Setting("EE_LOG_POINT_4_TEXT", required=False, label="ЖБД: пункт 4 - текст", note=_EE_BRIGADE_FIELDS + "."),
    sb.Setting("EE_LOG_POINT_5_HEADING", required=False, label="ЖБД: пункт 5 - заголовок", note="{battalion}."),
    sb.Setting("EE_LOG_POINT_5_INTRO", required=False, label="ЖБД: пункт 5 - вступ",
               note="{unit}, {number}, {date} - БР «вхід вихід» цього дня. Далі - ті самі абзаци, що й у БР."),
    sb.Setting("EE_LOG_POINT_6_HEADING", required=False, label="ЖБД: пункт 6 - заголовок"),
    sb.Setting("EE_LOG_POINT_6_INTRO", required=False, label="ЖБД: пункт 6 - вступ",
               note="{date} - день виконання, {unit}, {order_number} і {order_date} - БР «вхід вихід» "
                    "попереднього дня."),
    sb.Setting("EE_LOG_ENTRY_LINE", required=False, label="ЖБД: рядок входу чи переміщення",
               note="Рядок пункту 6 на людину: {subdivision}, {person}, {from}, {to}, {task}."),
    sb.Setting("EE_LOG_EXIT_LINE", required=False, label="ЖБД: рядок виходу",
               note="Рядок пункту 6 на людину: {subdivision}, {person}, {from}, {status_text} («Текст у витязі з ЖБД» "
                    "таблиці «Статуси»)."),
)

ENTRY_EXIT_PLACE_COLUMNS = (
    sb.Column("category", "Де людина", sb.NUMBER_TEXT, nonempty=True, width=30,
              note=f"Значення клітинки дня ОБЛІК.xlsx: {', '.join(ENTRY_EXIT_COMBAT_VALUES)}; рядок "
                   f"«{ENTRY_EXIT_OTHER_PLACE}» - будь-який інший статус (людина в районі зосередження)."),
    sb.Column("from_text", "Звідки", nonempty=True, width=90, wrap=True,
              note='Після звання й ПІБ у БР: напр. "з батальйонного району оборони".'),
    sb.Column("to_text", "Куди", width=60, wrap=True,
              note=f'Напр. "в батальйонний район оборони". У рядку «{ENTRY_EXIT_OTHER_PLACE}» не потрібно: куди людина '
                   "вибуває, пише таблиця «Статуси»."),
)

ENTRY_EXIT_STATUS_COLUMNS = (
    sb.Column("status", "Статус", nonempty=True, width=30,
              note='Статус з ОБЛІК.xlsx: регістр і крапка в кінці не важать; кілька написань - через "|", напр. '
                   '"Задув|задут". "100_БПШП" у табелі - статус БПШП.'),
    sb.Column("br_text", "Текст у БР", width=90, wrap=True,
              note="Куди й навіщо людина вибуває з позиції - після «Звідки» (таблиця «Місця»). Порожньо - вихід у цей "
                   "статус не оформлюється (його неможливо передбачити наперед)."),
    sb.Column("extract_text", "Текст у витязі з ЖБД", width=60, wrap=True,
              note="Те саме в пункті 6 витягу з ЖБД (уже виконано). Порожньо - «Текст у БР»."),
    sb.Column("entry", "Вхід з цього статусу", sb.BOOL, default=True, width=14, center=True,
              note="Ні - з цього статусу людина не могла вийти на позиції (напр. СЗЧ, полон): БР на вхід не "
                   "оформлюється. Порожньо - Так."),
    sb.Column("from_text", "Звідки при вході", required=False, width=40, wrap=True,
              note=f"Звідки людина виходить на позиції з цього статусу, напр. \"з району зосередження свого "
                   f"підрозділу\". Порожньо - як у рядку «{ENTRY_EXIT_OTHER_PLACE}» таблиці «Місця»."),
)

# Кому ставиться завдання в БР "вхід вихід" (рішення користувача): за
# замовчуванням - "Командиру <підрозділ>" організувати переміщення людини, а
# завдання - з БЧС. Тут - підрозділи, де інакше: звертання до іншої посадової
# особи (напр. начальнику штабу), завдання напряму військовослужбовцю
# ("Капітану ... переміститися ...") і/або завдання з колонки ОБЛІК.xlsx, а не
# з БЧС (ці підрозділи БЧС не подають). Самому начальнику штабу (посада
# "Посада начальника штабу" аркуша "Загальні") завдання - завжди напряму й з
# ОБЛІК.xlsx. Назви підрозділів - лише в книзі.
ENTRY_EXIT_RECIPIENT_COLUMNS = (
    sb.Column("subdivisions", "Підрозділ", sb.LIST, nonempty=True, width=30,
              note="Як у колонці ПІДРОЗДІЛ ОБЛІК.xlsx (чи «В ЯКОМУ ПІДРОЗДІЛІ» аркуша ПРИДАНІ); кілька написань - через "
                   "кому. Регістр і пробіли не важать."),
    sb.Column("addressee", "Кому ставиться завдання", width=30,
              note="Звертання на початку абзацу замість «Командиру <підрозділ>», напр. «Начальнику штабу». Порожньо - "
                   "«Командиру <підрозділ>»."),
    sb.Column("direct", "Напряму військовослужбовцю", sb.BOOL, default=False, width=16, center=True,
              note="Так - абзац звернений до самої людини: «Капітану ПЕТРЕНКУ Івану Івановичу до ... переміститися "
                   "...» (тексти «… - завдання напряму» таблиці «Тексти вхід/вихід»)."),
    sb.Column("from_bchs", "Завдання з БЧС", sb.BOOL, default=True, width=14, center=True,
              note="Ні - завдання з колонки «Завдання яке виконує військовослужбовець подають в БЧС» ОБЛІК.xlsx "
                   "(впишіть його там за посадою); оновлення з БЧС цих людей не чіпає."),
)

DEFAULT_ENTRY_EXIT_TEXTS = {
    "EE_BR_DOCUMENT": "БОЙОВЕ РОЗПОРЯДЖЕННЯ",
    "EE_EXTRACT_DOCUMENT": "ВИТЯГ З БОЙОВОГО РОЗПОРЯДЖЕННЯ",
    "EE_TITLE": "{document} КОМАНДИРА {unit} №{number} КСП {city} ({coordinates}), 06.00 {date}. "
                "Карта 1:25000 видання 2024 року.",
    "EE_POINT_1_HEADING": "1. ВИСНОВКИ З ОЦІНЮВАННЯ ПРОТИВНИКА ТА ЙМОВІРНИЙ ХАРАКТЕР ЙОГО ДІЙ",
    "EE_POINT_1_TEXT": "Згідно розвідувальних відомостей, розвідувальна інформація, та розвідувальних даних що надходять.",
    "EE_POINT_2_HEADING": "2. ЗАВДАННЯ, ЩО ВИКОНУЮТЬСЯ СИЛАМИ І ЗАСОБАМИ СТАРШОГО КОМАНДИРА НА НАПРЯМКУ ДІЙ БАТАЛЬЙОНУ",
    "EE_POINT_2_TEXT": "За викликом засобами старшого начальника уражаються цілі відповідно до таблиці вогню артилерії "
                       "згідно плану.",
    # Пункту "Бойове завдання батальйону" в БР немає (рішення користувача).
    "EE_POINT_3_HEADING": "",
    "EE_POINT_3_TEXT": "",
    "EE_POINT_4_HEADING": "3. БОЙОВЕ ЗАВДАННЯ ПІДРОЗДІЛАМ.",
    "EE_POINT_4_INTRO": "На виконання бойового розпорядження {brigade} №{brigade_number} від {previous_date} з метою "
                        "недопущення десантування противника та його прориву в оборонні порядки, а також для "
                        "підтримання боєздатності підрозділів до відбиття можливих атак, забезпечення своєчасної "
                        "готовністю до реагування на зміни в оперативній обстановці, для нарощування сил і засобів щоб "
                        "нанести вогневе ураження з вогневих позиціях, постах спостереження, взводних і ротних опорних "
                        "пунктах майданчиках зльоту БпЛА у межах батальйонного району оборони, проведення заходів із "
                        "заміни (ротації) особового складу щоб підвищити ефективність виконання бойових (спеціальних) "
                        "завдань, забезпечення належного морально-психологічного і фізичного стану командирам "
                        "підрозділів {battalion_full} здійснити, включно із приданими силами прийнятими в оперативне "
                        "підпорядкування, здійснити:",
    "EE_ENTRY_PARAGRAPH": "{addressee} до {deadline} організувати переміщення особового складу з метою "
                          "забезпечення належного виконання бойових (спеціальних) завдань, проведення ротаційних "
                          "заходів та підтримання боєздатності підрозділу, здійснити переміщення {person} {from} {to} "
                          "із завданням {task}, до окремого розпорядження.",
    "EE_EXIT_PARAGRAPH": "{addressee} до {deadline} організувати переміщення особового складу з метою "
                         "проведення ротаційних заходів та підтримання боєздатності підрозділу, здійснити переміщення "
                         "{person} {from} {status_text}, до окремого розпорядження.",
    "EE_DIRECT_ENTRY_PARAGRAPH": "{recipient} до {deadline} переміститися {from} {to} із завданням {task}, до "
                                 "окремого розпорядження.",
    "EE_DIRECT_EXIT_PARAGRAPH": "{recipient} до {deadline} переміститися {from} {status_text}, до окремого "
                                "розпорядження.",
    "EE_ENTRY_TIME": "09.00",
    "EE_EXIT_TIME": "24.00",
    "EE_POINT_5_HEADING": "4. ЧАС ГОТОВНОСТІ ДО ДІЙ",
    "EE_POINT_5_TEXT": "Готовність до виконання завдань – з отримання даного розпорядження.",
    "EE_LOG_POINT_4_HEADING": "4. Коротке викладення отриманого бойового завдання (розпорядження) (у тому числі його "
                              "номер та дата).",
    "EE_LOG_POINT_4_TEXT": "На виконання бойового розпорядження командира {brigade} №{brigade_number} від {previous_date} "
                           "продовжити ведення стійкої позиційної оборони батальйонного району оборони, із завданням не "
                           "допустити висадки противника, стійко обороняти займані позиції, нанести йому вогневе "
                           "ураження та перешкодити просуванню в глибину оборони.",
    "EE_LOG_POINT_5_HEADING": "5. Рішення командира військової частини ({battalion}) та бойові завдання, поставлені "
                              "підпорядкованим частинам (підрозділам).",
    "EE_LOG_POINT_5_INTRO": "На виконання бойового розпорядження командира {unit} №{number} від {date}, здійснити:",
    "EE_LOG_POINT_6_HEADING": "6. Відомості про виконання бойового (спеціального) завдання, ведення бойових дій (бою), "
                              "у тому числі за придані (підтримуючі) підрозділи.",
    "EE_LOG_POINT_6_INTRO": "{date} відповідно до бойового розпорядження командира {unit} №{order_number} від "
                            "{order_date} здійснено переміщення особового складу:",
    "EE_LOG_ENTRY_LINE": "{subdivision} – {person} {from} {to} із завданням {task};",
    "EE_LOG_EXIT_LINE": "{subdivision} – {person} {from} {status_text};",
}

DEFAULT_ENTRY_EXIT_PLACES = (
    {"category": ENTRY_EXIT_OTHER_PLACE, "from_text": "з району зосередження", "to_text": ""},
    {"category": "100", "from_text": "з батальйонного району оборони", "to_text": "в батальйонний район оборони"},
    {"category": "70", "from_text": "з РОП", "to_text": "на РОП для здійснення чергування на КСП"},
    {"category": "170", "from_text": "з ВОП (ТМП)",
     "to_text": "на ВОП або ТМП (територію між позиціями) для здійснення оборони позиції"},
)


def _exit_status(status, br_text, extract_text, entry=True, from_text=""):
    return {"status": status, "br_text": br_text, "extract_text": extract_text, "entry": entry, "from_text": from_text}


_TO_ASSEMBLY_AREA = "в район зосередження"
DEFAULT_ENTRY_EXIT_STATUSES = (
    _exit_status("ВЛК", f"{_TO_ASSEMBLY_AREA} та вибути на проходження військово-лікарської комісії",
                 f"{_TO_ASSEMBLY_AREA} для проходження військово-лікарської комісії"),
    _exit_status("ВП", f"{_TO_ASSEMBLY_AREA} та вибути в щорічну основну відпустку згідно з графіком відпусток",
                 f"{_TO_ASSEMBLY_AREA} для вибуття в щорічну основну відпустку згідно з графіком відпусток"),
    _exit_status("ВПС", f"{_TO_ASSEMBLY_AREA} та вибути у відпустку за сімейними обставинами",
                 f"{_TO_ASSEMBLY_AREA} для вибуття у відпустку за сімейними обставинами"),
    _exit_status("Навч", f"{_TO_ASSEMBLY_AREA} та вибути на навчання", f"{_TO_ASSEMBLY_AREA} для вибуття на навчання"),
    _exit_status("ППД", f"{_TO_ASSEMBLY_AREA} та переміститися до пункту постійної дислокації",
                 f"{_TO_ASSEMBLY_AREA} для переміщення до пункту постійної дислокації"),
    _exit_status("ВД", f"{_TO_ASSEMBLY_AREA} та вибути у відрядження", f"{_TO_ASSEMBLY_AREA} для вибуття у відрядження"),
    _exit_status("30", f"{_TO_ASSEMBLY_AREA} та приступити до виконання завдань з підтримання життєдіяльності "
                       "підрозділів",
                 f"{_TO_ASSEMBLY_AREA} для виконання завдань з підтримання життєдіяльності підрозділів"),
    _exit_status("ПРВДБ", f"{_TO_ASSEMBLY_AREA}, здати посаду та обов’язки й переміститися до іншого підрозділу у "
                          "складі бригади для продовження військової служби та виконання подальших завдань у новому "
                          "підрозділі",
                 f"{_TO_ASSEMBLY_AREA} для здачі посади та обов’язків і переміщення до іншого підрозділу у складі "
                 "бригади"),
    _exit_status("ПРВДВЧ", f"{_TO_ASSEMBLY_AREA}, здати посаду та обов’язки й переміститися до іншої військової "
                           "частини для продовження військової служби та виконання подальших завдань у новій "
                           "військовій частині",
                 f"{_TO_ASSEMBLY_AREA} для здачі посади та обов’язків і переміщення до іншої військової частини"),
    _exit_status("ВПСЗ", f"{_TO_ASSEMBLY_AREA} та вибути у відпустку за станом здоров’я",
                 f"{_TO_ASSEMBLY_AREA} для вибуття у відпустку за станом здоров’я"),
    # Приданий у своєму підрозділі (рішення користувача): на позиції - з району
    # зосередження свого підрозділу, з позицій - туди ж.
    _exit_status("ВСПД", f"{_TO_ASSEMBLY_AREA} свого підрозділу", f"{_TO_ASSEMBLY_AREA} свого підрозділу",
                 from_text="з району зосередження свого підрозділу"),
    # Приданий повертається в підпорядкування своєму підрозділу - далі ним не
    # розпоряджаються, тож входу з цього статусу немає.
    _exit_status("ПОВЕР", f"{_TO_ASSEMBLY_AREA} та повернутися в підпорядкування своєму підрозділу",
                 f"{_TO_ASSEMBLY_AREA} для повернення в підпорядкування своєму підрозділу", entry=False),
    # Статуси, які неможливо передбачити наперед і з яких людина не могла
    # вийти на позиції (рішення користувача): ні входу, ні виходу.
    *({"status": status, "br_text": "", "extract_text": "", "entry": False, "from_text": ""} for status in (
        "НОВ", "РРез", "СЗЧ", "Задув|задут", "Розп", "Звіль", "ВПБП", "Аршт|Арешт", "БЗВП", "Адап", "ЗВФН", "ШП",
        "ЛМР", "БПШП", "БЗ", "полон", "Інт", "Загиб", "Смерть", "КФАХ",
    )),
)

# ---------------------------------------------------------------- оформлення аркушів

_EDIT_HINT = "Редагуйте жовті клітинки «Значення». Колонку «Параметр» не змінюйте: за нею програма знаходить рядок."
_LINES_HINT = "«Кінець» порожньо - діє досі; кілька підстав в одній клітинці - з нового рядка (Alt+Enter)."
_BRACES_HINT = "Написи у фігурних дужках програма заміняє сама - не чіпайте їх."
_STATUS_CODES_HINT = "Статуси табеля тут - коди: перейменування статусу в табелі (аркуш «Статуси» його книги) підхоплюється само."

NUMBERS_TITLE = "Номери документів - за днями обраного місяця"
NUMBERS_HINT = (
    "Рядок - день місяця, обраного при запуску («попередній» - останній день попереднього місяця). Програма "
    "заповнює номери сама, якщо при запуску відповісти «Так» на «Зчитати обрану папку з документами?» (книга має "
    "бути закрита в Excel). Вписувати вручну теж можна."
)

# Підказка під смугою кожної таблиці (перше речення - ще й опис таблиці на
# аркуші "Інструкція").
TABLE_HINTS = {
    LOG_WAR_SHEET: f"Журнали бойових дій батальйону: журнал - рядок з періодом дії. {_LINES_HINT} Група «{LOG_WAR_GROUP}» "
                   "у пунктах рапорту; також - шапка витягу з ЖБД.",
    BN_SHEET: f"Бойові накази батальйону: наказ - рядок з періодом дії. {_LINES_HINT} Група «{BN_GROUP}» у пунктах рапорту.",
    HIGHER_REFERENCES_SHEET: "Документи бригади, корпусу: рядок - документ і група, до якої він належить (на назву групи "
                             "посилаються пункти рапорту). Звірка рапорту з файлами ці документи не перевіряє. " + _LINES_HINT,
    OTHER_REFERENCES_SHEET: "Групи підстав для окремих категорій (РТГр, ЗРАДН ...): рядок - документ і його група (на назву "
                            "групи посилаються пункти рапорту). " + _LINES_HINT,
    CHANGES_SHEET: "Накази, якими вже виплачено за минулі місяці (перший і останній день місяця), - для «Прошу внести "
                   "зміни в наказ ...» у рапорті змін.",
    POINTS_SHEET: f"Пункти й категорії рапорту на особовий склад. Кожен пункт - помаранчевий рядок «{POINT_ROW_MARKER}» (його "
                  "«Підстави» діють для всіх категорій пункту) і під ним категорії - статуси з колонки СТАТУС ОБЛІК.xlsx. "
                  f"Нова категорія - новий рядок під своїм пунктом. Групи підстав - з аркуша «{REFERENCES_BOOK_SHEET}». "
                  + _STATUS_CODES_HINT,
    COMMANDER_POINTS_SHEET: f"Пункти й категорії рапорту командира/ТВО. Налаштовуються окремо, так само: рядок "
                            f"«{POINT_ROW_MARKER}» і під ним категорії пункту.",
    NOT_PAID_EXCEPTIONS_SHEET: "Коли статус невиплати не враховувати. Статус невиплати (пункт NOT_PAID) не враховується для "
                               "людини, якщо протягом місяця в неї є й один зі статусів праворуч (напр. СЗЧ, коли людину "
                               "виведено в розпорядження - РОЗП чи Розп, регістр не важить). Порядок у датах "
                               "не важить. " + _STATUS_CODES_HINT,
    SECTION_TEXTS_SHEET: "Текст кожного пункту в рапорті на особовий склад і в рапорті командира. Пункт - так само, як у "
                         f"таблицях аркуша «{POINTS_BOOK_SHEET}». " + _BRACES_HINT,
    REPORT_TEXTS_SHEET: f"Шапка, вступ, прохання й підзаголовки рапорту. {_EDIT_HINT} {_BRACES_HINT}",
    SUBDIVISION_TEXTS_SHEET: "Абзаци завдань підрозділів у щоденному БР і ті самі абзаци в минулому часі - для витягу з ЖБД. "
                             "Варіант (1, 2, 3 ...) обираєте в терміналі перед генерацією БР; підрозділу без абзацу в "
                             "обраному варіанті - абзац варіанта 1. Порядок рядків варіанта 1 - порядок абзаців у БР. "
                             "{battalion}, {unit}, {city}, {coordinates} програма заміняє сама.",
    TASK_TEXTS_SHEET: f"Тексти тижневого бойового розпорядження (ЗАВДАННЯ). {_EDIT_HINT} {_BRACES_HINT}",
    ALWAYS_IN_BR_SHEET: "Хто завжди в бойових розпорядженнях: людина з цього списку потрапляє в щоденне БР, витяг з "
                        "ЖБД і БР «вхід вихід» і в дні статусу невиплати (Задув, СЗЧ ...), коли вона все одно на "
                        "позиціях, - у ці дні вона ніби лишається там, де була. Рапорт це не змінює. Рядок - ПІБ.",
    POSITIONS_SHEET: "Позиції підрозділів, їхні колишні й нові назви. Один рядок - одна позиція, дата в заголовку - перший "
                     "день, коли діють назви під нею. У кожному документі (ЩОДЕННА, ЗАВДАННЯ, витяги з БР і з ЖБД) - "
                     "назви, чинні на його дату.\n"
                     "Позиції перейменували - у вільній колонці впишіть у заголовок дату замість «дд.мм.рррр», а під ним - "
                     "нові назви. Назва не змінилась - лишіть клітинку порожньою чи повторіть назву (вона стане сірою); "
                     f"позиції більше немає - «{POSITION_REMOVED}».\n"
                     "У тексті підрозділу (таблиця «Тексти підрозділів») {РОП}, {ВОП}, {ПВ}, {ГБ} ... - його позиції цього "
                     "типу: «РОП «СТАДІОН»», кілька - «ВОП «БМВ» та «МЕРСЕДЕС»». Порядок - як рядки тут. Новий тип - просто "
                     "рядок з ним тут і напис {тип} у тексті. {назва ТИП} - лише назва в лапках, без типу. У завданнях "
                     "ЗАВДАННЯ - ще й чия позиція: {РОП 1 рмп}, {назва РОП 1 рмп}.",
    ACQUAINTANCE_PEOPLE_SHEET: "Посадові особи й ТВО: хто ознайомлюється з БР (аркуш доведення в кінці кожного БР, "
                               "крім витягів) - людина потрапляє в аркуш, якщо її скорочена посада є в шапці цього БР "
                               "(рядок заступників, напр. ЗКБзО, чи «КОМАНДИРУ ...», напр. 1 рмп), у порядку шапки. "
                               "ТВО - рядок тієї самої посади з «ТВО» = Так: у дні, коли штатного немає, він не в РВЗ "
                               "(відпустка, відрядження, шпиталь ...) чи сам ТВО вищої посади (напр. ЗКБ замість КБ), "
                               "у документах ТВО замість штатного - якщо ТВО сам у РВЗ. «ТВО» = Ні - ТВО вимкнено: "
                               "рядок лишається на наступний раз. ЗКБ замість КБ, а ТВО на посаду ЗКБ немає - він "
                               "виконує обов'язки обох: ЗКБ лишається в шапці БР і в завданнях ЗАВДАННЯ, а в аркуші "
                               "доведення його немає, бо БР підписує він сам. На посаді заступника нікого - його немає "
                               "в шапці БР, у завданнях ЗАВДАННЯ й в аркуші доведення. Командир батальйону - скорочена посада КБ, "
                               "начальник штабу - НШ-ЗКБ (перші літери посад з аркуша «Загальні»): їхні ТВО підписують "
                               "БР і потрапляють у рапорт командира/ТВО.",
    TVO_SHEET: "Коли штатний на посаді, а коли замість нього діє ТВО (колонка «ТВО» таблиці вище). Штатного шукаю в "
               "ОБЛІК.xlsx за ПІБ (командира батальйону й начальника штабу - ще й за посадою).",
    ACQUAINTANCE_TEXTS_SHEET: f"Заголовок, підзаголовок і колонки аркуша доведення. {_EDIT_HINT} {_BRACES_HINT}",
    LANTERN_SHEET: "Ліхтарик під таблицею аркуша доведення: рядок - елемент, у тому самому порядку. Порожньо - рядка "
                   f"немає. {_BRACES_HINT}",
    TASK_VARIANTS_SHEET: "Варіанти переліку завдань у ЗАВДАННЯ. Який варіант брати, програма питає в терміналі перед "
                         "генерацією БР («по черзі» - по одному на кожне БР бат). Рядок - завдання підрозділу у варіанті "
                         "з цим номером; рядок лише з номером - порожній варіант. Позиції з аркуша «Позиції» - типом і "
                         "підрозділом: {РОП 1 рмп}, {ХАБ втз} ... - тоді нова назва там зміниться і тут, і у витязі з ЖБД.",
    GENERAL_SHEET: f"Назви батальйону, посади командира й начальника штабу, адресати БР, населений пункт і координати КСП, "
                   f"група Signal з файлами БЧС. {_EDIT_HINT}",
    SUBDIVISIONS_SHEET: "Підрозділи батальйону: як у колонці ПІДРОЗДІЛ ОБЛІК.xlsx (напр. «Підрозділ 1»), у тому порядку, у якому "
                        "вони стоять у рядку «КОМАНДИРУ ...» БР. «Категорія в рапорті» - для підрозділу, усі люди якого "
                        "в рапорті мають одну категорію (напр. МЕДИК).",
    APPROVALS_SHEET: "Хто погоджує рапорт: остання сторінка рапорту на особовий склад, рапорту командира/ТВО і рапорту "
                     "змін - блок «ПОГОДЖЕНО:» на кожен рядок, у тому самому порядку. Таблиця порожня - сторінки "
                     "погодження немає.",
    ENTRY_EXIT_TEXTS_SHEET: f"Тексти БР «вхід вихід» (переміщення особового складу на позиції й з позицій) і витягу з "
                            f"ЖБД до нього. {_EDIT_HINT} {_BRACES_HINT}",
    ENTRY_EXIT_PLACES_SHEET: "Звідки й куди переміщується людина: рядок - значення дня ОБЛІК.xlsx (100, 70, 170) і "
                             f"«{ENTRY_EXIT_OTHER_PLACE}» - решта статусів (район зосередження).",
    ENTRY_EXIT_STATUSES_SHEET: "Статуси, у які людина вибуває з позицій, і з яких може на них вийти: «Текст у БР» - "
                               "куди й навіщо (порожньо - вихід не оформлюється); «Вхід з цього статусу» = Ні - статус, "
                               "з якого на позиції не виходять (СЗЧ, полон ...); «Звідки при вході» - якщо не з району "
                               "зосередження (напр. ВСПД - свого підрозділу). Статусу немає в таблиці - вихід у нього не "
                               "оформлюється, програма скаже про це жовтим.",
    ENTRY_EXIT_RECIPIENTS_SHEET: "Кому ставиться завдання в БР «вхід вихід», якщо не «Командиру <підрозділ>»: звертання "
                                 "(напр. «Начальнику штабу»), завдання напряму військовослужбовцю, завдання з колонки "
                                 "ОБЛІК.xlsx замість БЧС. Начальнику штабу - завжди напряму й з ОБЛІК.xlsx.",
}

_ROWS_HINT = (
    "Новий запис - у порожній рядок під таблицею; бракує рядків - вставте рядок усередині таблиці (правою кнопкою на "
    "номері рядка -> «Вставити»). Назви таблиць у смугах «■» і заголовки колонок не змінюйте."
)
# (аркуш, назва над таблицями, підказка, колір ярлика, таблиці згори донизу,
# скільки колонок зліва не гортаються) - аркуші з кількома таблицями.
BOOK_SHEETS = (
    (REFERENCES_BOOK_SHEET, "Підстави - документи, на які посилається рапорт",
     "ЖБД і БН батальйону, документи вищого штабу, групи підстав для окремих категорій і накази виплат за минулі "
     "місяці. " + _ROWS_HINT, sb.TAB_REFERENCES,
     (LOG_WAR_SHEET, BN_SHEET, HIGHER_REFERENCES_SHEET, OTHER_REFERENCES_SHEET, CHANGES_SHEET), 0),
    (POINTS_BOOK_SHEET, "Пункти рапорту - категорії виплат і їхні підстави",
     "Пункти й категорії обох рапортів і винятки невиплати. " + _ROWS_HINT, sb.TAB_REPORT,
     (POINTS_SHEET, COMMANDER_POINTS_SHEET, NOT_PAID_EXCEPTIONS_SHEET), 2),
    (TEXTS_BOOK_SHEET, "Тексти рапорту",
     "Тексти пунктів і решта текстів рапорту. Налаштовується рідко. " + _ROWS_HINT, sb.TAB_TEXTS,
     (SECTION_TEXTS_SHEET, REPORT_TEXTS_SHEET), 0),
    (APPROVALS_BOOK_SHEET, "Погодження - хто погоджує рапорт",
     "Сторінка «ПОГОДЖЕНО:» наприкінці рапорту. " + _ROWS_HINT, sb.TAB_REPORT, (APPROVALS_SHEET,), 0),
    (TASKS_BOOK_SHEET, "БР і ЗАВДАННЯ - хто в БР і тексти бойових розпоряджень",
     "Хто завжди в БР, абзаци завдань підрозділів у БР, тексти й варіанти тижневого ЗАВДАННЯ. Налаштовується рідко. "
     + _ROWS_HINT, sb.TAB_TEXTS, (ALWAYS_IN_BR_SHEET, SUBDIVISION_TEXTS_SHEET, TASK_TEXTS_SHEET, TASK_VARIANTS_SHEET), 0),
    (ENTRY_EXIT_BOOK_SHEET, "Вхід і вихід - БР на переміщення особового складу",
     "Тексти БР «вхід вихід», місця (звідки й куди) і статуси виходу з позицій. Налаштовується рідко. " + _ROWS_HINT,
     sb.TAB_TEXTS, (ENTRY_EXIT_TEXTS_SHEET, ENTRY_EXIT_PLACES_SHEET, ENTRY_EXIT_STATUSES_SHEET,
                    ENTRY_EXIT_RECIPIENTS_SHEET), 0),
    (POSITIONS_BOOK_SHEET, "Позиції - позиції підрозділів для текстів БР",
     "Позиції, що підставляються в тексти підрозділів (аркуш «БР і ЗАВДАННЯ»). " + _ROWS_HINT +
     " Виняток - дата в заголовку «Назва з ...»: її вписуєте ви.", sb.TAB_TEXTS, (POSITIONS_SHEET,), 0),
    (ACQUAINTANCE_BOOK_SHEET, "Доведення - аркуш доведення БР, ТВО і ліхтарик",
     "Хто ознайомлюється з БР і хто ТВО, тексти аркуша доведення й ліхтарика (останній аркуш кожного БР, крім "
     "витягів). " + _ROWS_HINT, sb.TAB_TEXTS,
     (ACQUAINTANCE_PEOPLE_SHEET, TVO_SHEET, ACQUAINTANCE_TEXTS_SHEET, LANTERN_SHEET), 0),
    (GENERAL_BOOK_SHEET, "Загальні - назви батальйону, посади, підрозділи",
     "Налаштовується один раз. " + _ROWS_HINT, sb.TAB_GENERAL, (GENERAL_SHEET, SUBDIVISIONS_SHEET), 0),
)
# [(аркуш, таблиця чи None), ...] - усі таблиці теперішнього вигляду книги.
BOOK_TABLES = (
    (NUMBERS_SHEET, None),
    *((sheet_name, table) for sheet_name, _title, _hint, _color, tables, _frozen in BOOK_SHEETS for table in tables),
)

INSTRUCTIONS_TITLE = "НАЛАШТУВАННЯ: БР і рапорти на додаткову винагороду"
INSTRUCTIONS_INTRO = (
    "Усе, що налаштовується під ваш батальйон, - у цій книзі (замість колишніх змінних constants.py і "
    "resources/data.json): кілька аркушів, на більшості - кілька таблиць зі смугою «■ назва». Назви таблиць і "
    "заголовки колонок не змінюйте; пояснення колонки - у примітці до її заголовка (червоний кутик). Помилку в книзі "
    "програма покаже при запуску: аркуш, таблицю, рядок і колонку."
)


def _at(table):
    """(аркуш, таблиця чи None) - куди веде посилання на таблицю з "Інструкції"."""
    sheet_name, section, _legacy = _where(table)
    return sheet_name, section


INSTRUCTIONS_TASKS = (
    ("Новий місяць: номери щоденних БР, ЗАВДАННЯ і БЗ (або програма зчитає їх з папки з документами сама)",
     (_at(NUMBERS_SHEET),)),
    ("Новий ЖБД чи БН - новий рядок (у попереднього впишіть «Кінець»)", (_at(LOG_WAR_SHEET), _at(BN_SHEET))),
    ("Новий документ бригади чи корпусу", (_at(HIGHER_REFERENCES_SHEET),)),
    ("Нова підстава для РТГр, ЗРАДН та інших окремих категорій", (_at(OTHER_REFERENCES_SHEET),)),
    ("Наказ, яким виплачено за минулий місяць", (_at(CHANGES_SHEET),)),
    (f"Нова категорія - рядок під своїм пунктом; новий пункт - рядок «{POINT_ROW_MARKER}» з категоріями",
     (_at(POINTS_SHEET),)),
    ("Те саме для рапорту командира/ТВО", (_at(COMMANDER_POINTS_SHEET),)),
    ("Коли статус невиплати не враховувати (напр. СЗЧ, коли людину виведено в розпорядження)", (_at(NOT_PAID_EXCEPTIONS_SHEET),)),
    ("Текст нового пункту рапорту чи зміна текстів рапорту", (_at(SECTION_TEXTS_SHEET), _at(REPORT_TEXTS_SHEET))),
    ("Хто погоджує рапорт (сторінка «ПОГОДЖЕНО:» наприкінці рапорту)", (_at(APPROVALS_SHEET),)),
    ("Хто має бути в усіх БР і в дні статусу невиплати (напр. «Задув», коли людина все одно на позиціях)",
     (_at(ALWAYS_IN_BR_SHEET),)),
    ("Хто ознайомлюється з БР (аркуш доведення), ТВО (замість штатного, коли той не в РВЗ) і ліхтарик",
     (_at(ACQUAINTANCE_PEOPLE_SHEET), _at(TVO_SHEET), _at(ACQUAINTANCE_TEXTS_SHEET), _at(LANTERN_SHEET))),
    (f"Позиції (РОП, ВОП, ПВ ...) перейменували - у заголовок вільної колонки «{NEXT_POSITION_NAMES_HEADER}» впишіть дату, "
     "а під ним нові назви: у кожному документі буде назва, чинна на його дату",
     (_at(POSITIONS_SHEET),)),
    ("Тексти завдань підрозділів у БР, тексти й варіанти тижневого ЗАВДАННЯ",
     (_at(SUBDIVISION_TEXTS_SHEET), _at(TASK_TEXTS_SHEET), _at(TASK_VARIANTS_SHEET))),
    ("Назва батальйону, посади командира й начальника штабу, адресати БР", (_at(GENERAL_SHEET),)),
    ("Населений пункт і координати КСП (для бойових розпоряджень)", (_at(GENERAL_SHEET),)),
    ("Тексти БР «вхід вихід», звідки й куди переміщується людина, статуси виходу з позицій",
     (_at(ENTRY_EXIT_TEXTS_SHEET), _at(ENTRY_EXIT_PLACES_SHEET), _at(ENTRY_EXIT_STATUSES_SHEET))),
    ("Кому ставиться завдання в БР «вхід вихід» (начальнику штабу, напряму військовослужбовцю, завдання з ОБЛІК.xlsx)",
     (_at(ENTRY_EXIT_RECIPIENTS_SHEET),)),
    ("Група Signal з файлами БЧС і файл БЧС поза Signal (завдання в БР «вхід вихід»)", (_at(GENERAL_SHEET),)),
    ("Підрозділи батальйону (порядок у рядку «КОМАНДИРУ ...» БР)", (_at(SUBDIVISIONS_SHEET),)),
)
INSTRUCTIONS_TIPS = (
    "Дати - дд.мм.рррр або звичайна дата Excel. «Так»/«Ні» - зі списку в клітинці (зелене - Так, сіре - Ні). Кілька "
    "значень в одній клітинці - через кому; кілька рядків тексту - Alt+Enter.",
    "Новий запис - у порожній рядок під таблицею; бракує - вставте рядок усередині таблиці (правою кнопкою на номері "
    "рядка -> «Вставити»). Порожні рядки програма пропускає. Власні колонки праворуч таблиці - можна, програма їх не читає.",
)


# ---------------------------------------------------------------- читання


def _rows(workbook, table, columns, optional_sheet=False):
    """Рядки таблиці table (sb.read_rows), де номер рядка книги лежить у самому
    рядку під ключем "_row" (для повідомлень про помилку вже після читання)."""
    sheet_name, section, legacy = _where(table)
    rows = sb.read_rows(workbook, sheet_name, columns, optional_sheet=optional_sheet, section=section, legacy_sheet=legacy)
    return [{**row, "_row": row_number} for row_number, row in rows]


# День у заголовку колонки назв: 12.12.2026 чи 12.12.26.
_DAY_IN_HEADER_RE = re.compile(r"(?<![\d.])(\d{1,2})\.(\d{1,2})\.(\d{4}|\d{2})(?!\d)")


def _positions_place(header=None, row=None):
    return sb.location(_label(POSITIONS_SHEET), row, header)


def _position_names_header(value):
    """Заголовок колонки назв позицій у єдиному вигляді: «Назва позиції» (без
    дати), «Назва з 12.12.2026» (у книзі можна й «... з 12.12.26», зі своїм
    уточненням чи саму дату), вільна колонка - NEXT_POSITION_NAMES_HEADER. None -
    інша колонка. З якого дня діють назви, не видно (напр. «Назва до ...») -
    SettingsError: інакше вони мовчки не потрапили б у документи."""
    written = sb.cell_text(value)
    text = sb.normalize_name(written)
    for header in (POSITION_NAME_HEADER, NEXT_POSITION_NAMES_HEADER):
        if text == sb.normalize_name(header):
            return header
    if not re.match(r"назва|(з )?\d{1,2}\.\d{1,2}\.\d", text):
        return None
    days = _DAY_IN_HEADER_RE.findall(text)
    if len(days) == 1 and not re.search(r"\b(до|по) \d", text):
        day, month, year = map(int, days[0])
        try:
            return f"Назва з {date(year if year > 99 else 2000 + year, month, day).strftime(sb.DATE_FORMAT)}"
        except ValueError:
            pass
    raise sb.SettingsError(f"{_positions_place(written)}: не зрозуміло, з якого дня діють ці назви. Впишіть у заголовок "
                           "їхній перший день, напр. «Назва з 12.12.2026».")


def _names_from(header):
    """Перший день (date) назв під заголовком header (_position_names_header): без
    дати - найперший з можливих, вільна колонка - найостанніший."""
    if header in (POSITION_NAME_HEADER, NEXT_POSITION_NAMES_HEADER):
        return date.min if header == POSITION_NAME_HEADER else date.max
    return to_date(header.split()[-1])


def _read_positions(workbook):
    """Рядки таблиці "Позиції підрозділів"; "names" - {заголовок: назва} кожної
    колонки назв (_position_names_header), порожня клітинка - ""."""
    sheet_name, section, legacy = _where(POSITIONS_SHEET)
    columns = {}
    for value in sb.table_headers(workbook, sheet_name, POSITION_COLUMNS, section=section, legacy_sheet=legacy):
        if sb.normalize_name(sb.cell_text(value)) in ("діє з", "діє до"):
            # Так аркуш виглядав лише 27.12.2026, але копія книги з того дня могла
            # лишитись - і в документах були б разом і старі, і нові назви.
            raise sb.SettingsError(f"{_positions_place(sb.cell_text(value))}: тепер один рядок - одна позиція. Нову назву "
                                   "впишіть у рядок старої під заголовком «Назва з 12.12.2026» (перший день нової назви), а "
                                   "колонки «Діє з» і «Діє до» видаліть.")
        header = _position_names_header(value)
        if header in columns:
            raise sb.SettingsError(f"{_positions_place(sb.cell_text(value))}: таких колонок дві - лишіть одну чи виправте дату.")
        if header is not None:
            columns[header] = replace(_position_names_column(header), header=value)
    if not columns:
        raise sb.SettingsError(f"{_positions_place()}: немає колонки з назвами - «Назва з 12.12.2026» (дата - перший день "
                               "цих назв).")
    rows = []
    for row in _rows(workbook, POSITIONS_SHEET, (*POSITION_COLUMNS, *columns.values())):
        names = {header: row.pop(header) for header in columns}
        for header, name in names.items():
            if name and not re.search(r"\w", name):
                raise sb.SettingsError(f"{_positions_place(header, row['_row'])}: «{name}» - не назва. Назва не змінилась - "
                                       f"лишіть клітинку порожньою, позиції більше немає - впишіть «{POSITION_REMOVED}».")
        if names.get(NEXT_POSITION_NAMES_HEADER):
            raise sb.SettingsError(f"{_positions_place(NEXT_POSITION_NAMES_HEADER, row['_row'])}: назва є, а дати в заголовку "
                                   "немає. Впишіть замість «дд.мм.рррр» перший день нових назв, напр. «Назва з 12.12.2026».")
        if all(not name or _is_removed(name) for name in names.values()):
            raise sb.SettingsError(f"{_positions_place(row=row['_row'])}: у позиції немає жодної назви. Впишіть її під датою, "
                                   "з якої вона діє, або видаліть рядок.")
        rows.append({**row, "names": names})
    return rows


def _is_removed(name):
    """Чи це напис «ЗНЯТО» («ЗНЯТА» ...) замість назви позиції."""
    return sb.normalize_name(name).startswith(sb.normalize_name(POSITION_REMOVED)[:-1])


def _check_unique(rows, key, table, header):
    seen = {}
    for row in rows:
        value = row[key]
        if value in seen:
            raise sb.SettingsError(f"{sb.location(_label(table), row.get('_row'), header)}: {value!r} уже є в рядку {seen[value]}.")
        seen[value] = row.get("_row")


def _day_order(row):
    return (0, 0) if row["day"] == sb.PREVIOUS_MONTH_DAY else (1, row["day"])


def _number_sheet_name(workbook, name):
    """Аркуш з номерами словника name: спільний "Номери документів", а в книзі
    номерів етапу, записаній до його появи, - колишній окремий аркуш."""
    legacy = LEGACY_NUMBER_SHEETS.get(name)
    if sb.find_sheet(workbook, NUMBERS_SHEET) is None and legacy and sb.find_sheet(workbook, legacy) is not None:
        return legacy
    return NUMBERS_SHEET


def _read_number_table(workbook, name):
    sheet_name = _number_sheet_name(workbook, name)
    if sheet_name == NUMBERS_SHEET and name not in LEGACY_NUMBER_SHEETS and sb.find_sheet(workbook, NUMBERS_SHEET) is None:
        # Книга номерів, записана колись окремими аркушами, - номерів
        # "вхід вихід" у ній немає.
        return []
    pairs = NUMBER_TABLES[name]
    rows = []
    for row in _rows(workbook, sheet_name, (DAY_COLUMN, *(column for _field, column in pairs))):
        values = {field: row[column.key] for field, column in pairs}
        # Рядок "попередній" (перехідний день) завжди є в щоденних БР, а в
        # ЗАВДАННЯ й БЗ - лише якщо там щось вписано.
        if row["day"] == sb.PREVIOUS_MONTH_DAY and name != DAILY and not any(values.values()):
            continue
        rows.append({"day": row["day"], **values, "_row": row["_row"]})
    _check_unique(rows, "day", sheet_name, DAY_COLUMN.header)
    return sorted(rows, key=_day_order)


def read_number_tables(workbook):
    """{ім'я словника NUMBER_OF_DOCUMENTS_BRS_*: [рядок, ...]} у порядку днів."""
    return {name: _read_number_table(workbook, name) for name in NUMBER_TABLES}


def read_references(workbook):
    """Рядки чотирьох таблиць підстав -> один список {group, start, end, lines,
    higher_hq, id}: у таблицях ЖБД і БН група - назва таблиці, у таблиці
    вищого штабу "Вищий штаб" = Так."""
    rows = []
    for sheet_name, group, higher_hq in REFERENCE_SHEETS:
        columns = _OWN_REFERENCE_COLUMNS if group else GROUP_REFERENCE_COLUMNS
        for row in _rows(workbook, sheet_name, columns):
            rows.append({
                "group": group or row["group"], "start": row["start"], "end": row["end"], "lines": row["lines"],
                "higher_hq": higher_hq, "id": row["id"], "_row": row["_row"],
            })
    return rows


def _is_point_row(row):
    words = re.sub(r"[\W_]+", " ", row["category"]).strip().casefold()
    return not words or words == POINT_ROW_MARKER


def read_point_blocks(workbook, sheet_name):
    """Таблиця пунктів sheet_name -> (рядки пунктів {point, general, column}, рядки
    категорій {point, category, grounds, exclude_general, прапорці, column}).
    Рядок "весь пункт" (чи без категорії) - сам пункт, решта - його категорії;
    порожній "Пункт" - пункт з рядка вище."""
    points, categories, current = [], [], ""
    for row in _rows(workbook, sheet_name, POINT_BLOCK_COLUMNS):
        point = row["point"] or current
        if not point:
            raise sb.SettingsError(f"{sb.location(_label(sheet_name), row['_row'], 'Пункт')}: не вказано пункт (а вище немає рядка пункту).")
        current = point
        if _is_point_row(row):
            used = next((column for column in POINT_BLOCK_COLUMNS
                         if column.key in _CATEGORY_ONLY_KEYS and row[column.key] not in (None, "", [])), None)
            if used is not None:
                raise sb.SettingsError(
                    f'{sb.location(_label(sheet_name), row["_row"], used.header)}: у рядку "{POINT_ROW_MARKER}" ця колонка не діє - '
                    "задайте її в рядках категорій пункту."
                )
            points.append({"point": point, "general": row["grounds"], "column": row["column"], "_row": row["_row"]})
        else:
            categories.append({
                "point": point, "category": row["category"], "grounds": row["grounds"],
                "exclude_general": row["exclude_general"],
                **{key: default if row[key] is None else row[key] for key, default in _CATEGORY_FLAGS.items()},
                "column": row["column"], "_row": row["_row"],
            })
    return points, categories


def _read_not_paid_exceptions(workbook):
    """Рядки таблиці "Винятки невиплати" або None, якщо її в книзі ще немає
    (книга, створена до її появи: діють початкові винятки, а load_settings
    переписує книгу в теперішній вигляд - уже з цією таблицею)."""
    if not sb.has_table(workbook, *_where(NOT_PAID_EXCEPTIONS_SHEET)):
        return None
    rows, seen = [], {}
    for row in _rows(workbook, NOT_PAID_EXCEPTIONS_SHEET, NOT_PAID_EXCEPTION_COLUMNS):
        key = row["status"].strip().upper()
        if key in seen:
            raise sb.SettingsError(
                f'{sb.location(_label(NOT_PAID_EXCEPTIONS_SHEET), row["_row"], "Статус невиплати")}: статус уже є в рядку {seen[key]}.'
            )
        seen[key] = row["_row"]
        rows.append(row)
    return rows


def not_paid_exceptions(settings):
    """NOT_PAID_IGNORED_WHEN_CONFIRMED_BY: {статус: {підтверджуючі статуси}}."""
    rows = settings.get("not_paid_exceptions")
    if rows is None:
        rows = DEFAULT_NOT_PAID_EXCEPTIONS
    return {row["status"]: set(row["confirmed_by"]) for row in rows}


def _texts(workbook, table):
    sheet_name, section, legacy = _where(table)
    return sb.read_texts(workbook, sheet_name, section=section, legacy_sheet=legacy)


def _has_subdivision_category_column(workbook):
    """Чи є в таблиці "Підрозділи" колонка "Категорія в рапорті"."""
    sheet_name, section, legacy = _where(SUBDIVISIONS_SHEET)
    keys = sb.table_column_keys(workbook, sheet_name, SUBDIVISION_COLUMNS, section=section, legacy_sheet=legacy)
    return "report_category" in keys


def _read_entry_exit(workbook):
    """Таблиці аркуша "Вхід і вихід": {"entry_exit_texts", "entry_exit_places",
    "entry_exit_statuses"} - None для таблиці, якої в книзі немає."""
    result = {}
    for key, table, columns in (
        ("entry_exit_texts", ENTRY_EXIT_TEXTS_SHEET, None),
        ("entry_exit_places", ENTRY_EXIT_PLACES_SHEET, ENTRY_EXIT_PLACE_COLUMNS),
        ("entry_exit_statuses", ENTRY_EXIT_STATUSES_SHEET, ENTRY_EXIT_STATUS_COLUMNS),
        ("entry_exit_recipients", ENTRY_EXIT_RECIPIENTS_SHEET, ENTRY_EXIT_RECIPIENT_COLUMNS),
    ):
        if not sb.has_table(workbook, *_where(table)):
            result[key] = None
        elif columns is None:
            result[key] = _texts(workbook, table)
        else:
            result[key] = _rows(workbook, table, columns)
    return result


def read_settings(path):
    """Книга -> словник налаштувань."""
    general_sheet, general_section, general_legacy = _where(GENERAL_SHEET)
    with sb.open_for_reading(path) as workbook:
        points, categories = read_point_blocks(workbook, POINTS_SHEET)
        commander_points, commander_categories = read_point_blocks(workbook, COMMANDER_POINTS_SHEET)
        settings = {
            "general": sb.read_settings_sheet(workbook, general_sheet, GENERAL_SETTINGS, section=general_section,
                                              legacy_sheet=general_legacy),
            "numbers": read_number_tables(workbook),
            "references": read_references(workbook),
            "changes_orders": _rows(workbook, CHANGES_SHEET, CHANGES_COLUMNS, optional_sheet=True),
            "points": points,
            "categories": categories,
            "commander_points": commander_points,
            "commander_categories": commander_categories,
            "section_texts": _rows(workbook, SECTION_TEXTS_SHEET, SECTION_TEXT_COLUMNS),
            "report_texts": _texts(workbook, REPORT_TEXTS_SHEET),
            "subdivisions": _rows(workbook, SUBDIVISIONS_SHEET, SUBDIVISION_COLUMNS),
            "subdivision_texts": _rows(workbook, SUBDIVISION_TEXTS_SHEET, SUBDIVISION_TEXT_COLUMNS),
            "task_texts": _texts(workbook, TASK_TEXTS_SHEET),
            "task_variants": _rows(workbook, TASK_VARIANTS_SHEET, TASK_VARIANT_COLUMNS),
            "not_paid_exceptions": _read_not_paid_exceptions(workbook),
            # Таблиці немає (книга, створена до її появи) - список порожній;
            # load_settings дописує її в книгу сам (_upgrade_layout).
            "always_in_br": (_rows(workbook, ALWAYS_IN_BR_SHEET, ALWAYS_IN_BR_COLUMNS)
                             if sb.has_table(workbook, *_where(ALWAYS_IN_BR_SHEET)) else []),
            # Аркуша "Позиції" немає (книга, створена до його появи) - позицій
            # немає; load_settings дописує аркуш сам.
            "positions": _read_positions(workbook) if sb.has_table(workbook, *_where(POSITIONS_SHEET)) else [],
            # Аркуша "Доведення" немає (книга, створена до його появи) - людей
            # немає, тексти початкові; load_settings дописує аркуш сам.
            "acquaintance_people": (_rows(workbook, ACQUAINTANCE_PEOPLE_SHEET, ACQUAINTANCE_PEOPLE_COLUMNS)
                                    if sb.has_table(workbook, *_where(ACQUAINTANCE_PEOPLE_SHEET)) else []),
            "acquaintance_texts": (_texts(workbook, ACQUAINTANCE_TEXTS_SHEET)
                                   if sb.has_table(workbook, *_where(ACQUAINTANCE_TEXTS_SHEET)) else None),
            "lantern_texts": (_texts(workbook, LANTERN_SHEET)
                              if sb.has_table(workbook, *_where(LANTERN_SHEET)) else None),
            "tvo_texts": _texts(workbook, TVO_SHEET) if sb.has_table(workbook, *_where(TVO_SHEET)) else None,
            # Таблиці немає (книга, створена до її появи) - ніхто не погоджує;
            # load_settings додає її в книгу сам (_upgrade_layout).
            "approvals": _rows(workbook, APPROVALS_SHEET, APPROVAL_COLUMNS, optional_sheet=True),
            # Аркуша "Вхід і вихід" немає (книга, створена до його появи) - None:
            # діють початкові тексти, а load_settings дописує аркуш у книгу сам.
            **_read_entry_exit(workbook),
        }
    return settings


# ---------------------------------------------------------------- побудова структур constants.py


def point_key(text):
    """Ключ пункту: "30" -> 30 (як число в колонці дати ОБЛІК.xlsx), "NOT_PAID" -> "NOT_PAID"."""
    text = str(text).strip()
    return int(text) if text.isdigit() else text


def section_key(name):
    """Ключ PARAGRAPH_MAP для підрозділу name - так само, як generate_content_br_general
    приводить колонку ПІДРОЗДІЛ (без пробілів, нижній регістр); "Підрозділ 1,
    Підрозділ 2" - складена секція кількох підрозділів (ключ лишається з ", ")."""
    parts = [part.replace(" ", "").lower() for part in str(name).split(",")]
    return ", ".join(part for part in parts if part)


# "Кінець" підстави, яку ще не закрито (constants.py).
OPEN_END = "31.12.9999"


def _reference_entry(row, today):
    entry = {"start": row["start"], "end": row["end"] or today, "lines": list(row["lines"])}
    if row.get("id"):
        entry["id"] = row["id"]
    return entry


def build_reference_groups(reference_rows, today):
    """{назва групи (нормалізована): (назва як у книзі, [запис, ...])} - записи
    {"start", "end", "lines"[, "id"]} у порядку рядків. Порожній "Кінець" -
    today (діє досі), як колись datetime.now() у constants.py."""
    groups = {}
    for row in reference_rows:
        _name, entries = groups.setdefault(sb.normalize_name(row["group"]), (row["group"], []))
        entries.append(_reference_entry(row, today))
    return groups


def _higher_hq_groups(reference_rows, today):
    """BR_HIGHT_UNIT: {група: [записи таблиці "Підстави вищого штабу"]} - лише
    ці підстави звірка рапорту (checker_accounting/report_checker.py) не
    перевіряє з файлами."""
    result = {}
    for row in reference_rows:
        if row["higher_hq"]:
            result.setdefault(row["group"], []).append(_reference_entry(row, today))
    return result


def _resolve_groups(names, groups):
    """Записи груп names. Група без жодного рядка на аркуші "Підстави" -
    порожня, а не помилка: напр. РТГр розформували й усі її підстави
    видалили, а категорії РТГр у пунктах рапорту лишились на майбутнє.
    Програма працює далі; людина, що потрапить у таку категорію, отримає
    порожню підставу і жовте "Немає підстави для виплати" в рапорті
    (generate_report_for_get_money._log_missing_basis), а щойно рядки групи
    повернуться на аркуш - вони підхопляться без жодних інших змін."""
    entries = []
    for name in names:
        group = groups.get(sb.normalize_name(name))
        if group is not None:
            entries.extend(group[1])
    return entries


def _column_value(names):
    """Колонка(и) підстав: [] -> None, одна -> рядок, кілька -> кортеж (як у constants.py)."""
    if not names:
        return None
    return names[0] if len(names) == 1 else tuple(names)


_EXCLUDE_ALL_WORDS = {"всі", "все", "усі", "all", "так", "т"}
_EXCLUDE_NONE_WORDS = {"", "ні", "н", "no", "-"}


def _exclude_value(text):
    word = text.strip().casefold()
    if word in _EXCLUDE_NONE_WORDS:
        return []
    if word in _EXCLUDE_ALL_WORDS:
        return "all"
    return sb.split_list(text)


_RESERVED_CATEGORY_NAMES = {"general", "column_basis_from_tracking"}


def build_categories(point_rows, category_rows, groups, sheet_name):
    """Рядки пунктів і категорій таблиці sheet_name -> словник формату
    MONEY_REPORT_CATEGORIES: {пункт: {"general": [...],
    ["column_basis_from_tracking": ...,] категорія: {"grounds", "use_brs", ...,
    "column_basis_from_tracking"}, ...}}. Порядок пунктів - як рядків "весь
    пункт" (пункти без такого рядка - за першою категорією), категорій - як
    рядків: перший збіг статусу перемагає (resolve_status_category)."""
    categories = {}
    for row in point_rows:
        point = point_key(row["point"])
        if point in categories:
            raise sb.SettingsError(
                f'{sb.location(_label(sheet_name), row.get("_row"), "Пункт")}: пункт {point!r} уже є вище '
                f'(рядок "{POINT_ROW_MARKER}" - один на пункт).'
            )
        config = {"general": _resolve_groups(row["general"], groups)}
        column = _column_value(row["column"])
        if column is not None:
            config["column_basis_from_tracking"] = column
        categories[point] = config

    for row in category_rows:
        point = point_key(row["point"])
        config = categories.setdefault(point, {"general": []})
        name = row["category"]
        where = sb.location(_label(sheet_name), row.get("_row"), "Категорія")
        if name in _RESERVED_CATEGORY_NAMES:
            raise sb.SettingsError(f"{where}: {name!r} - службова назва, оберіть іншу.")
        if name in config:
            raise sb.SettingsError(f"{where}: категорія {name!r} уже є в пункті {point!r}.")
        config[name] = {
            "grounds": _resolve_groups(row["grounds"], groups),
            "use_brs": row["use_brs"],
            "use_brs_from_selected_folder": row["use_brs_from_selected_folder"],
            "exclude_general": _exclude_value(row["exclude_general"]),
            "default": row["default"],
            "generate_br": row["generate_br"],
            "include_to_report": row["include_to_report"],
            "required_basis": row["required_basis"],
            "column_basis_from_tracking": _column_value(row["column"]),
        }
    return categories


def _section_texts(rows, key):
    return {str(point_key(row["point"])): row[key] for row in rows if row[key]}


def build_report_static(settings):
    """MONEY_REPORT_STATIC (колишній data.json["data_statik_report_for_get_additional_money"]):
    тексти таблиці "Загальні тексти рапорту" + SECTIONS/COMMANDER_SECTIONS з "Тексти пунктів"."""
    _check_unique(settings["section_texts"], "point", SECTION_TEXTS_SHEET, "Пункт")
    return {
        **settings["report_texts"],
        "SECTIONS": _section_texts(settings["section_texts"], "report"),
        "COMMANDER_SECTIONS": _section_texts(settings["section_texts"], "commander"),
    }


def build_task_order_variants(rows, positions=None):
    """TASK_ORDER_VARIANTS: [[(підрозділ, завдання), ...], ...] у порядку номерів
    варіантів; рядок лише з номером - порожній варіант (тимчасовий фолбек на
    варіант 1, generate_documents_br_weekly_task.py). Написи позицій ({РОП дшр}
    ...) лишаються як у книзі: яка назва діє, видно лише за датою документа
    (content/text_variants.py). positions - підставити ці позиції
    (expand_task_positions), без огляду на дати."""
    variants = {}
    for row in rows:
        pairs = variants.setdefault(row["variant"], [])
        if row["title"] or row["text"]:
            if not (row["title"] and row["text"]):
                header = "Завдання" if row["title"] else "Підрозділ"
                raise sb.SettingsError(f"{sb.location(_label(TASK_VARIANTS_SHEET), row.get('_row'), header)}: потрібні і підрозділ, і завдання.")
            pairs.append(tuple(
                row[column] if positions is None else
                expand_task_positions(row[column], positions, sb.location(_label(TASK_VARIANTS_SHEET), row.get("_row"), header))
                for column, header in (("title", "Підрозділ"), ("text", "Завдання"))))
    return [variants[number] for number in sorted(variants)]


def build_subdivision_categories(subdivision_rows):
    """{ключ підрозділу (section_key): категорія рапорту} - підрозділи, усі люди
    яких у рапорті мають одну категорію (колонка "Категорія в рапорті")."""
    return {section_key(row["name"]): row["report_category"] for row in subdivision_rows if row.get("report_category")}


_PLACEHOLDER_RE = re.compile(r"\{([^{}]+)\}")
# Написи в текстах підрозділів, які підставляють генератори БР і витягу з ЖБД.
SUBDIVISION_TEXT_FIELDS = frozenset({"battalion", "unit", "city", "coordinates"})


def _position_key(text):
    return " ".join(str(text).split()).casefold()


def build_positions(settings):
    """POSITIONS: кожна назва кожної позиції таблиці "Позиції підрозділів" окремо -
    [{"subdivisions", "type", "name", "start", "end"}, ...], де start і end -
    перший і останній день назви (date, включно; None - без межі)."""
    positions = []
    for row in settings.get("positions") or []:
        current = None
        for header, name in sorted(row["names"].items(), key=lambda item: _names_from(item[0])):
            if not name or (current and current["name"] == name):
                continue  # назва та сама, що й до цього дня
            start = _names_from(header)
            if current:
                current["end"] = start - timedelta(days=1)
            current = None if _is_removed(name) else {
                "subdivisions": row["subdivisions"], "type": row["type"], "name": name,
                "start": None if start == date.min else start, "end": None}
            if current:
                positions.append(current)
    return positions


def _owner_keys(name):
    """{ключ підрозділу} тексту name (кілька підрозділів - через кому)."""
    return {section_key(part) for part in str(name).split(",") if part.strip()}


def _positions_of(owners, positions, position_type=None):
    """Рядки таблиці "Позиції підрозділів" для підрозділів owners (_owner_keys), з
    position_type - лише цього типу (_position_key); у порядку таблиці й без
    огляду на дати."""
    return [row for row in positions if (position_type is None or _position_key(row["type"]) == position_type)
            and owners & {section_key(name) for name in row["subdivisions"]}]


def _acts_on(row, day):
    """Чи діє назва (рядок build_positions) в день day (date; None - будь-коли)."""
    start, end = row.get("start"), row.get("end")
    return day is None or ((start is None or start <= day) and (end is None or day <= end))


def _quoted_list(names, separator=", ", last=" та "):
    quoted = [f"«{name}»" for name in names]
    return quoted[0] if len(quoted) == 1 else separator.join(quoted[:-1]) + last + quoted[-1]


# {назва ТИП} - лише назва позиції в лапках, без типу: для речень, де тип стоїть у
# відмінку ("вогневою позицією {назва Вогнева позиція мінбатр}").
_NAME_ONLY_PREFIX = "назва "


def _split_name_only(key):
    """(ключ напису без "назва ", чи потрібна лише назва)."""
    return (key[len(_NAME_ONLY_PREFIX):], True) if key.startswith(_NAME_ONLY_PREFIX) else (key, False)


def _text_need(placeholder, name):
    """(тип, підрозділи, чи лише назва) - яких позицій потребує напис {placeholder}
    у тексті підрозділу name."""
    position_type, name_only = _split_name_only(_position_key(placeholder))
    return position_type, _owner_keys(name), name_only


def _task_need(placeholder, positions):
    """Те саме для завдання ЗАВДАННЯ - {ТИП підрозділ}; тип None - такого типу в
    таблиці "Позиції підрозділів" немає (чи не вказано, чия позиція)."""
    key, name_only = _split_name_only(_position_key(placeholder))
    types = sorted({_position_key(row["type"]) for row in positions}, key=len, reverse=True)
    position_type = next((known for known in types if key.startswith(known + " ")), None)
    return position_type, set() if position_type is None else _owner_keys(key[len(position_type):]), name_only


def _position_text(rows, name_only, day, where):
    """Назви рядків rows, що діють у день day, з типом попереду (name_only - без
    нього): ВОП «ПЕРША», «ДРУГА» та «ТРЕТЯ». Жоден не діє - SettingsError."""
    acting = [row for row in rows if _acts_on(row, day)]
    if not acting:
        raise sb.SettingsError(f"{where} - у таблиці «{POSITIONS_SHEET}» немає назви, що діє {day.strftime(sb.DATE_FORMAT)} "
                               "(з якого дня діють назви - у заголовках їхніх колонок).")
    names = _quoted_list([" ".join(row["name"].split()) for row in acting])
    return names if name_only else f"{' '.join(acting[0]['type'].split())} {names}"


def expand_positions(text, name, positions, where, day=None):
    """Текст підрозділу name з підставленими позиціями (таблиця "Позиції
    підрозділів"), що діють у день day (None - без огляду на дати): {ТИП} -
    позиції підрозділу цього типу ("ВОП «БМВ» та «МЕРСЕДЕС»"), {назва ТИП} -
    лише назви. Лишаються лише SUBDIVISION_TEXT_FIELDS ({battalion}, {city} ...).
    Позицій для написа немає чи напис невідомий - SettingsError (where - де в
    книзі текст)."""
    if not text:
        return text

    def replace(match):
        if match.group(1) in SUBDIVISION_TEXT_FIELDS:
            return match.group(0)
        position_type, owners, name_only = _text_need(match.group(1), name)
        if not any(_position_key(row["type"]) == position_type for row in positions):
            raise sb.SettingsError(
                f"{where}: невідомий напис {{{match.group(1)}}}. Позиції пишуться за типом ({{РОП}}, {{ПВ}} ...), і тип "
                f"має бути в таблиці «{POSITIONS_SHEET}»; інші написи - "
                + ", ".join(f"{{{field}}}" for field in sorted(SUBDIVISION_TEXT_FIELDS)) + "."
            )
        rows = _positions_of(owners, positions, position_type)
        if not rows:
            raise sb.SettingsError(f"{where}: {{{match.group(1)}}} - а позицій цього типу для цього підрозділу в "
                                   f"таблиці «{POSITIONS_SHEET}» немає.")
        return _position_text(rows, name_only, day, f"{where}: {match.group(0)}")

    return _PLACEHOLDER_RE.sub(replace, text)


def expand_task_positions(text, positions, where, day=None):
    """Текст завдання ЗАВДАННЯ з підставленими позиціями, що діють у день day
    (None - без огляду на дати): {ТИП підрозділ} - позиції цього типу цього
    підрозділу ({РОП дшр} - "РОП «ПЕРША»"). Підрозділ пишеться завжди: завдання
    одного підрозділу часто називає позиції іншого. {назва ТИП підрозділ} - лише
    назва в лапках."""
    def replace(match):
        position_type, owners, name_only = _task_need(match.group(1), positions)
        rows = _positions_of(owners, positions, position_type)
        if not rows:
            raise sb.SettingsError(
                f"{where}: {match.group(0)} - таких позицій у таблиці «{POSITIONS_SHEET}» немає. У завданнях ЗАВДАННЯ "
                "позиції пишуться типом і підрозділом, напр. {РОП 1 рмп}.")
        return _position_text(rows, name_only, day, f"{where}: {match.group(0)}")

    return _PLACEHOLDER_RE.sub(replace, text) if text else text


def position_gaps(texts, tasks, positions, days):
    """{(тип, підрозділ): [день, ...]} - дні з days (date), на які для напису в
    текстах немає жодної чинної назви: такий документ не сформувати. texts -
    [(підрозділ, абзац), ...] ЩОДЕННА, tasks - тексти завдань ЗАВДАННЯ."""
    needs = [_text_need(placeholder, name)[:2] for name, text in texts
             for placeholder in _PLACEHOLDER_RE.findall(text or "") if placeholder not in SUBDIVISION_TEXT_FIELDS]
    needs += [_task_need(placeholder, positions)[:2] for text in tasks for placeholder in _PLACEHOLDER_RE.findall(text or "")]
    gaps = {}
    for position_type, owners in needs:
        rows = _positions_of(owners, positions, position_type)
        missing = [day for day in days if not any(_acts_on(row, day) for row in rows)]
        if rows and missing:
            names = dict.fromkeys(name for row in rows for name in row["subdivisions"] if section_key(name) in owners)
            gaps[(" ".join(rows[0]["type"].split()), ", ".join(names))] = missing
    return gaps


# Колишній напис "решта позицій підрозділу" - тепер позиції пишуться за типами
# (рішення користувача): {позиції} замінюється на {ПВ}, {ГБ} ... (split_former_positions).
_FORMER_ALL_POSITIONS = "{позиції}"


def _split_former_positions(text, own_positions):
    """{позиції} -> {ТИП}, {ТИП} ... - типи позицій підрозділу, яких у тексті
    ще немає окремим написом, у порядку таблиці "Позиції підрозділів"."""
    if _FORMER_ALL_POSITIONS not in (text or ""):
        return text
    used = {_position_key(found) for found in _PLACEHOLDER_RE.findall(text)}
    types = []
    for row in own_positions:
        position_type = " ".join(row["type"].split())
        if _position_key(position_type) not in used and position_type not in types:
            types.append(position_type)
    if not types:
        return text  # позицій немає - лишається як є (build_company_sections пояснить, що виправити)
    return text.replace(_FORMER_ALL_POSITIONS, ", ".join(f"{{{position_type}}}" for position_type in types))


def split_former_positions(settings):
    """(settings з текстами підрозділів без {позиції}, чи щось змінилось)."""
    positions = settings.get("positions") or []
    rows, changed = [], False
    for row in settings.get("subdivision_texts") or []:
        own = _positions_of(_owner_keys(row["name"]), positions)
        new_row = dict(row)
        for column in ("br_text", "extract_text"):
            new_row[column] = _split_former_positions(row.get(column), own)
            changed = changed or new_row[column] != row.get(column)
        rows.append(new_row)
    return ({**settings, "subdivision_texts": rows} if changed else settings), changed


def text_variant(row):
    """Варіант рядка таблиці "Тексти підрозділів" (колонки немає чи порожньо - 1)."""
    return row.get("variant") or 1


def build_company_section_variants(text_rows, positions=None):
    """{варіант: (PARAGRAPH_MAP, PARAGRAPH_MAP_FOR_EXTRACT)} з таблиці "Тексти
    підрозділів" (колонка "Варіант"). Варіант 1 є завжди (хай і порожній).
    Написи позицій ({РОП} ...) лишаються як у книзі - назви підставляються за
    датою документа (content/text_variants.py); positions - підставити ці
    позиції (expand_positions), без огляду на дати."""
    variants, seen = {1: ({}, {})}, {}
    for row in text_rows:
        variant = text_variant(row)
        paragraph_map, extract_map = variants.setdefault(variant, ({}, {}))
        key = section_key(row["name"])
        if (variant, key) in seen:
            raise sb.SettingsError(
                f'{sb.location(_label(SUBDIVISION_TEXTS_SHEET), row.get("_row"), "Підрозділ")}: підрозділ {row["name"]!r} '
                f'у варіанті {variant} уже є в рядку {seen[(variant, key)]}.'
            )
        seen[(variant, key)] = row.get("_row")
        for column, header, target in (("br_text", "Текст у БР", paragraph_map),
                                       ("extract_text", "Текст у витязі з ЖБД", extract_map)):
            if row[column]:
                where = sb.location(_label(SUBDIVISION_TEXTS_SHEET), row.get("_row"), header)
                target[key] = row[column] if positions is None else expand_positions(row[column], key, positions, where)
    return dict(sorted(variants.items()))


def build_company_sections(subdivision_rows, text_rows, positions=None):
    """(SEQUENCE, PARAGRAPH_MAP, PARAGRAPH_MAP_FOR_EXTRACT) з таблиць
    "Підрозділи" і "Тексти підрозділів" (кожна - у власному порядку рядків;
    абзаци - варіанта 1, решта варіантів і positions -
    build_company_section_variants)."""
    sequence = [row["name"] for row in subdivision_rows]
    paragraph_map, extract_map = build_company_section_variants(text_rows, positions)[1]
    return sequence, paragraph_map, extract_map


def entry_exit_status_key(text):
    """Статус для порівняння (таблиця "Статуси" аркуша "Вхід і вихід" і
    клітинка дня ОБЛІК.xlsx): регістр, зайві пробіли й крапка в кінці не
    важать ("Задув." = "задув")."""
    return " ".join(str(text).split()).rstrip(".").strip().casefold()


def _entry_exit_rows(settings, key, defaults):
    rows = settings.get(key)
    return [dict(row) for row in defaults] if rows is None else rows


# Колишній початок абзаців: тепер звертання - {addressee} ("Командиру <підрозділ>"
# чи з таблиці "Кому ставиться завдання").
_FORMER_ADDRESSEE = "Командиру {subdivision}"
# Тексти, які можуть бути порожніми: тоді частини документа немає.
ENTRY_EXIT_OPTIONAL_TEXTS = frozenset({"EE_POINT_3_HEADING", "EE_POINT_3_TEXT"})
# Колишні початкові тексти таблиці "Тексти вхід/вихід", змінені згодом: текст,
# що лишився в книзі таким, як був (користувач його не правив), - новий, і в
# пам'яті (build_entry_exit_texts), і в книзі на місці, мовчки
# (_update_former_entry_exit_texts_in_book). Правлений текст не чіпається.
FORMER_ENTRY_EXIT_TEXTS = {
    # 25.12.2026 (рішення користувача): заголовок пункту 5 витягу з ЖБД - як у ЖБД.
    "EE_LOG_POINT_5_HEADING": ("5. Рішення командира ({battalion}) військової частини та бойові завдання, поставлені "
                               "підпорядкованим частинам (підрозділам).",),
}


def _is_former_entry_exit_text(key, value):
    text = " ".join(str(value or "").split())
    return any(text == " ".join(former.split()) for former in FORMER_ENTRY_EXIT_TEXTS.get(key, ()))


def build_entry_exit_texts(settings):
    """{параметр: текст} таблиці "Тексти вхід/вихід": аркуша ще немає -
    початкові; рядка, що з'явився пізніше (напр. "завдання напряму"), у книзі
    немає чи він порожній - початковий текст цього рядка (порожнім текст бути
    не може - validate_texts; крім ENTRY_EXIT_OPTIONAL_TEXTS - тоді частини
    документа немає). Колишнє "Командиру {subdivision}" в абзацах -
    {addressee}; колишній початковий текст (FORMER_ENTRY_EXIT_TEXTS) - новий."""
    texts = {key: value for key, value in (settings.get("entry_exit_texts") or {}).items()
             if str(value or "").strip() or key in ENTRY_EXIT_OPTIONAL_TEXTS}
    texts = {**DEFAULT_ENTRY_EXIT_TEXTS, **texts}
    for key in ("EE_ENTRY_PARAGRAPH", "EE_EXIT_PARAGRAPH"):
        texts[key] = str(texts.get(key) or "").replace(_FORMER_ADDRESSEE, "{addressee}")
    for key in FORMER_ENTRY_EXIT_TEXTS:
        if _is_former_entry_exit_text(key, texts.get(key)):
            texts[key] = DEFAULT_ENTRY_EXIT_TEXTS[key]
    return texts


def build_acquaintance_people(settings):
    """ACQUAINTANCE_PEOPLE: рядки таблиці "Хто ознайомлюється"; "tvo" - True
    (ТВО), False (ТВО вимкнено) чи None (штатний)."""
    return [{**{key: row.get(key) or "" for key in ("short", "position", "rank", "pib")}, "tvo": row.get("tvo")}
            for row in settings.get("acquaintance_people") or []]


def build_tvo_texts(settings):
    """{параметр: текст} таблиці "Коли діє ТВО" (рядка немає чи порожній - початковий)."""
    texts = settings.get("tvo_texts") or {}
    return {key: texts.get(key) or default for key, default in DEFAULT_TVO_TEXTS.items()}


def build_tvo_present_statuses(settings):
    """TVO_PRESENT_STATUSES: значення клітинки дня ОБЛІК.xlsx, при яких штатний на посаді."""
    return [item for item in re.split(r"[,;\s]+", build_tvo_texts(settings)["TVO_PRESENT_STATUSES"]) if item]


def build_acquaintance_texts(settings):
    """{параметр: текст} таблиці "Аркуш доведення" (рядка немає - початковий)."""
    return {**DEFAULT_ACQUAINTANCE_TEXTS, **(settings.get("acquaintance_texts") or {})}


def build_lantern_texts(settings):
    """{параметр: текст} таблиці "Ліхтарик" (рядка немає - початковий; порожній - рядка в документі немає)."""
    return {**DEFAULT_LANTERN_TEXTS, **(settings.get("lantern_texts") or {})}


def build_entry_exit_places(settings):
    """{"100"/"70"/"170"/"інший статус": {"from", "to"}} з таблиці "Місця"."""
    places, seen = {}, {}
    for row in _entry_exit_rows(settings, "entry_exit_places", DEFAULT_ENTRY_EXIT_PLACES):
        key = entry_exit_status_key(row["category"])
        if key in seen:
            raise sb.SettingsError(
                f'{sb.location(_label(ENTRY_EXIT_PLACES_SHEET), row.get("_row"), "Де людина")}: {row["category"]!r} уже є '
                f"в рядку {seen[key]}."
            )
        seen[key] = row.get("_row")
        places[key] = {"from": row["from_text"], "to": row["to_text"]}
    return places


def build_entry_exit_statuses(settings):
    """{статус (entry_exit_status_key): {"status", "br_text", "extract_text",
    "entry"}} з таблиці "Статуси" - кожне написання статусу (через "|") окремим ключем."""
    statuses, seen = {}, {}
    for row in _entry_exit_rows(settings, "entry_exit_statuses", DEFAULT_ENTRY_EXIT_STATUSES):
        entry = {
            "status": row["status"], "br_text": row["br_text"], "extract_text": row["extract_text"] or row["br_text"],
            "entry": row["entry"] is not False, "from_text": row.get("from_text") or "",
        }
        for name in row["status"].split("|"):
            key = entry_exit_status_key(name)
            if not key:
                continue
            if key in seen:
                raise sb.SettingsError(
                    f'{sb.location(_label(ENTRY_EXIT_STATUSES_SHEET), row.get("_row"), "Статус")}: статус {name.strip()!r} '
                    f"уже є в рядку {seen[key]}."
                )
            seen[key] = row.get("_row")
            statuses[key] = entry
    return statuses


def build_entry_exit_recipients(settings):
    """{section_key(підрозділ): {"addressee", "direct", "from_bchs"}} з таблиці
    "Кому ставиться завдання" (кожне написання підрозділу окремим ключем)."""
    recipients, seen = {}, {}
    for row in settings.get("entry_exit_recipients") or []:
        rule = {"addressee": (row.get("addressee") or "").strip(), "direct": row.get("direct") is True,
                "from_bchs": row.get("from_bchs") is not False}
        for name in row["subdivisions"]:
            key = section_key(name)
            if not key:
                continue
            if key in seen:
                raise sb.SettingsError(
                    f'{sb.location(_label(ENTRY_EXIT_RECIPIENTS_SHEET), row.get("_row"), "Підрозділ")}: підрозділ '
                    f"{name.strip()!r} уже є в рядку {seen[key]}."
                )
            seen[key] = row.get("_row")
            recipients[key] = rule
    return recipients


def build_constants(settings, today):
    """Усе, що constants.py бере з книги, крім номерів документів (ті залежать
    від обраного при запуску місяця - build_number_dicts). today -
    "дд.мм.рррр" для підстав без кінця."""
    general = settings["general"]
    groups = build_reference_groups(settings["references"], today)
    log_war = groups.get(sb.normalize_name(LOG_WAR_GROUP), (LOG_WAR_GROUP, []))[1]
    bn = groups.get(sb.normalize_name(BN_GROUP), (BN_GROUP, []))[1]
    positions = build_positions(settings)
    # Написи позицій ({РОП} ...) перевіряються одразу, поки відомий рядок книги, а
    # назви підставляються за датою документа (content/text_variants.py), тож у
    # самих текстах нижче написи лишаються.
    build_company_section_variants(settings["subdivision_texts"], positions)
    build_task_order_variants(settings["task_variants"], positions)
    sequence, paragraph_map, extract_map = build_company_sections(settings["subdivisions"], settings["subdivision_texts"])
    section_variants = build_company_section_variants(settings["subdivision_texts"])
    task_texts = settings["task_texts"]
    return SimpleNamespace(
        **{key: general[key] for key in UNIT_KEYS},
        HIGHER_COMMANDER_TITLE=general["HIGHER_COMMANDER_TITLE"],
        COMMANDER_TITLE=general["COMMANDER_TITLE"],
        SEQUENCE_HIGHER_COMMANDER=list(general["SEQUENCE_HIGHER_COMMANDER"]),
        KSP_CITY=general.get("KSP_CITY") or "",
        KSP_COORDINATES=general.get("KSP_COORDINATES") or "",
        MONEY_REPORT_GENERAL_REFERENCES_LOG_WAR=list(log_war),
        MONEY_REPORT_GENERAL_REFERENCES_BN=list(bn),
        BR_HIGHT_UNIT=_higher_hq_groups(settings["references"], today),
        MONEY_REPORT_CHANGES_ORDER_REFERENCES=[_reference_entry(row, today) for row in settings["changes_orders"]],
        MONEY_REPORT_CATEGORIES=build_categories(settings["points"], settings["categories"], groups, POINTS_SHEET),
        COMMANDER_MONEY_REPORT_CATEGORIES=build_categories(
            settings["commander_points"], settings["commander_categories"], groups, COMMANDER_POINTS_SHEET,
        ),
        MONEY_REPORT_STATIC=build_report_static(settings),
        BR_TASK_ORDER_TEXTS=dict(task_texts),
        TASK_ORDER_VARIANTS=build_task_order_variants(settings["task_variants"]),
        POSITIONS=positions,
        SEQUENCE=sequence,
        SUBDIVISION_REPORT_CATEGORIES=build_subdivision_categories(settings["subdivisions"]),
        PARAGRAPH_MAP=paragraph_map,
        PARAGRAPH_MAP_FOR_EXTRACT=extract_map,
        PARAGRAPH_MAP_VARIANTS={number: maps[0] for number, maps in section_variants.items()},
        PARAGRAPH_MAP_FOR_EXTRACT_VARIANTS={number: maps[1] for number, maps in section_variants.items()},
        NOT_PAID_IGNORED_WHEN_CONFIRMED_BY=not_paid_exceptions(settings),
        ALWAYS_IN_BR=[row["pib"] for row in settings.get("always_in_br") or []],
        REPORT_APPROVALS=[
            {key: row.get(key, "") for key in ("position", "rank", "name")} for row in settings.get("approvals", [])
        ],
        BCHS_SIGNAL_GROUP_NAME=general.get("BCHS_SIGNAL_GROUP_NAME") or "",
        BCHS_KEEP_FILE_NAME=general.get("BCHS_KEEP_FILE_NAME") or "",
        ENTRY_EXIT_TEXTS=build_entry_exit_texts(settings),
        ENTRY_EXIT_PLACES=build_entry_exit_places(settings),
        ENTRY_EXIT_STATUSES=build_entry_exit_statuses(settings),
        ENTRY_EXIT_RECIPIENTS=build_entry_exit_recipients(settings),
        ACQUAINTANCE_PEOPLE=build_acquaintance_people(settings),
        TVO_PRESENT_STATUSES=build_tvo_present_statuses(settings),
        ACQUAINTANCE_TEXTS=build_acquaintance_texts(settings),
        LANTERN_TEXTS=build_lantern_texts(settings),
    )


# ---------------------------------------------------------------- номери документів


def _month_length(month, year):
    return calendar.monthrange(year, month)[1]


def _previous_month(month, year):
    return (12, year - 1) if month == 1 else (month - 1, year)


def date_key_for_day(day, month, year):
    """Рядок аркуша номерів (день чи "попередній") -> ключ словника "дд.мм.рррр"
    обраного місяця, або None для дня, якого в цьому місяці немає."""
    if day == sb.PREVIOUS_MONTH_DAY:
        prev_month, prev_year = _previous_month(month, year)
        return f"{_month_length(prev_month, prev_year):02d}.{prev_month:02d}.{prev_year}"
    if day > _month_length(month, year):
        return None
    return f"{day:02d}.{month:02d}.{year}"


def number_fields(name):
    """Поля запису словника номерів name (напр. ["бат", "брг", "general_br_bat"])."""
    return [field for field, _column in NUMBER_TABLES[name]]


def number_dict_from_rows(rows, name, month, year):
    """Рядки таблиці номерів name -> словник {"дд.мм.рррр": {поле: номер}} обраного місяця."""
    fields = number_fields(name)
    result = {}
    for row in rows:
        key = date_key_for_day(row["day"], month, year)
        if key is not None:
            result[key] = {field: row.get(field, "") for field in fields}
    return result


def build_number_dicts(number_tables, month, year):
    """(EVERY_DAY, EVERY_WEEK, SAVE) - словники NUMBER_OF_DOCUMENTS_BRS_* для
    місяця month (число) року year. Номери "вхід вихід" - build_entry_exit_number_dict."""
    return tuple(number_dict_from_rows(number_tables[name], name, month, year) for name in (DAILY, WEEKLY, SAFETY))


def build_entry_exit_number_dict(number_tables, month, year):
    """NUMBER_OF_DOCUMENTS_BRS_ENTRY_EXIT: {"дд.мм.рррр": {"бат": номер}} для
    місяця month року year (колонка "Вхід/вихід бат №")."""
    return number_dict_from_rows(number_tables.get(ENTRY_EXIT, []), ENTRY_EXIT, month, year)


def day_labels(keys):
    """{ключ "дд.мм.рррр": рядок аркуша номерів (день чи "попередній")} для
    ключів словника номерів: дні основного (найчастішого серед keys) місяця -
    числом, останній день місяця перед ним - "попередній". Розбирається текст
    ключа, а не календарна дата, тож і "31.11.2026" (такого дня немає) лягає в
    рядок 31."""
    parsed = {}
    for key in keys:
        parts = str(key).split(".")
        if len(parts) == 3 and all(part.isdigit() for part in parts):
            parsed[key] = tuple(int(part) for part in parts)
    if not parsed:
        return {}
    # Основний - найчастіший місяць; за нічиєї (мало ключів, напр. лише
    # "31.10" і "01.11") - пізніший: єдиний "чужий" ключ - це останній день
    # попереднього місяця.
    counts = Counter((month, year) for _day, month, year in parsed.values())
    main_month, main_year = max(counts, key=lambda month_year: (counts[month_year], month_year[1], month_year[0]))
    previous = _previous_month(main_month, main_year)
    labels = {}
    for key, (day, month, year) in parsed.items():
        if (month, year) == (main_month, main_year) and 1 <= day <= 31:
            labels[key] = day
        elif (month, year) == previous and day == _month_length(month, year):
            labels[key] = sb.PREVIOUS_MONTH_DAY
    return labels


def write_number_fields(path, fields):
    """Записує номери в аркуш "Номери документів" книги path (решта книги не
    змінюється). fields - [(ім'я словника, поле, словник номерів, ключі), ...]:
    для кожного ключа з "ключі" пишеться словник[ключ][поле]. Повертає [(ім'я
    словника, ключ), ...] - ключі, для яких рядка дня в аркуші немає (не
    записані)."""
    columns = {(name, field): column for name, pairs in NUMBER_TABLES.items() for field, column in pairs}
    updates, written = {}, {}
    for name, field, number_dict, keys in fields:
        labels = day_labels(keys)
        for key in keys:
            label = labels.get(key)
            if label is None or key not in number_dict:
                continue
            updates.setdefault(label, {})[columns[(name, field)].key] = number_dict[key].get(field, "")
            written.setdefault(label, {})[(name, key)] = None
    if not updates:
        return []
    absent = sb.update_table_cells(path, NUMBERS_SHEET, DAY_COLUMN, NUMBER_COLUMNS[1:], updates)
    return [item for label, items in written.items() if label in absent for item in items]


def number_rows(number_dict, name):
    """Словник номерів name -> рядки таблиці номерів ({"day": день чи
    "попередній", поле: номер}); ключі не з основного місяця й не перехідний
    день відкидаються (day_labels)."""
    labels = day_labels(number_dict.keys())
    return [
        {"day": labels[key], **{field: "" if entry.get(field) is None else str(entry.get(field)) for field in number_fields(name)}}
        for key, entry in number_dict.items() if key in labels
    ]


def _number_sheet_rows(tables):
    """{ім'я словника: [рядок таблиці номерів]} -> рядки аркуша "Номери
    документів": один рядок на день, поля трьох таблиць - у своїх колонках."""
    by_day = {}
    for name, pairs in NUMBER_TABLES.items():
        for row in tables.get(name, []):
            combined = by_day.setdefault(row["day"], {"day": row["day"]})
            for field, column in pairs:
                combined[column.key] = row.get(field, "")
    return sorted(by_day.values(), key=_day_order)


def _write_numbers_sheet(workbook, tables):
    sb.write_table(workbook, NUMBERS_SHEET, NUMBER_COLUMNS, _number_sheet_rows(tables),
                   title=NUMBERS_TITLE, hint=NUMBERS_HINT, tab_color=sb.TAB_MONTHLY, frozen_columns=1)


def write_numbers_workbook(path, number_dicts):
    """Окрема книга лише з аркушем "Номери документів".
    number_dicts - {ім'я словника: словник номерів}."""
    workbook = sb.new_workbook()
    _write_numbers_sheet(workbook, {name: number_rows(number_dicts.get(name, {}), name) for name in NUMBER_TABLES})
    sb.save_workbook(workbook, path)


def read_numbers_workbook(path, keys_by_name):
    """Номери з книги path для ключів keys_by_name ({ім'я словника: [ключ, ...]}):
    {ім'я словника: {ключ: запис}} - лише ключі, рядок яких у книзі є."""
    with sb.open_for_reading(path) as workbook:
        tables = read_number_tables(workbook)
    result = {}
    for name, keys in keys_by_name.items():
        fields = number_fields(name)
        rows_by_day = {row["day"]: row for row in tables[name]}
        labels = day_labels(keys)
        result[name] = {
            key: {field: rows_by_day[labels[key]].get(field, "") for field in fields}
            for key in keys if labels.get(key) in rows_by_day
        }
    return result


# ---------------------------------------------------------------- запис


def _without_row_numbers(rows):
    return [{key: value for key, value in row.items() if key != "_row"} for row in rows]


def reference_sheet_rows(references):
    """Рядки підстав -> {таблиця: [рядок, ...]}: ЖБД і БН - у власні таблиці,
    решта - у таблицю вищого штабу чи інших підстав, рядки однієї групи поруч
    (групи - у порядку першої появи, записи групи - у своєму порядку)."""
    by_sheet = {sheet_name: [] for sheet_name, _group, _higher_hq in REFERENCE_SHEETS}
    for row in references:
        group = sb.normalize_name(row["group"])
        if row["higher_hq"]:
            sheet_name = HIGHER_REFERENCES_SHEET
        elif group == sb.normalize_name(LOG_WAR_GROUP):
            sheet_name = LOG_WAR_SHEET
        elif group == sb.normalize_name(BN_GROUP):
            sheet_name = BN_SHEET
        else:
            sheet_name = OTHER_REFERENCES_SHEET
        by_sheet[sheet_name].append(row)
    for sheet_name in (HIGHER_REFERENCES_SHEET, OTHER_REFERENCES_SHEET):
        order = {}
        for row in by_sheet[sheet_name]:
            order.setdefault(sb.normalize_name(row["group"]), len(order))
        by_sheet[sheet_name].sort(key=lambda row: order[sb.normalize_name(row["group"])])
    return by_sheet


def point_block_rows(point_rows, category_rows):
    """Рядки пунктів і категорій -> рядки таблиці пунктів: кожен пункт - рядок
    "весь пункт" і під ним його категорії (у своєму порядку)."""
    point_by_key, categories_by_key = {}, {}
    for row in point_rows:
        point_by_key.setdefault(str(point_key(row["point"])), row)
    for row in category_rows:
        categories_by_key.setdefault(str(point_key(row["point"])), []).append(row)
    rows = []
    for key in [*point_by_key, *(key for key in categories_by_key if key not in point_by_key)]:
        point_row = point_by_key.get(key, {})
        point = point_row.get("point", key)
        rows.append({
            "point": point, "category": POINT_ROW_MARKER, "grounds": point_row.get("general", []),
            "column": point_row.get("column", []), "_style": "point",
        })
        rows.extend({**category, "_dim": ("point",)} for category in categories_by_key.get(key, []))
    return rows


def _positions_section(rows):
    """Таблиця "Позиції підрозділів": колонки назв - як у рядках rows, від давніших
    до новіших, і вільна - для наступного перейменування. Назва та сама, що
    ліворуч, - сіра: видно, які позиції перейменовано."""
    headers = {header for row in rows for header in row["names"]} or {POSITION_NAME_HEADER}
    headers = sorted(headers | {NEXT_POSITION_NAMES_HEADER}, key=_names_from)
    second_names = len(POSITION_COLUMNS) + 2
    return sb.Section(
        POSITIONS_SHEET, TABLE_HINTS[POSITIONS_SHEET],
        columns=(*POSITION_COLUMNS, *map(_position_names_column, headers)),
        rows=[{**row, **row["names"]} for row in _without_row_numbers(rows)],
        paint=lambda sheet, first_row, _written: sb.dim_repeated_values(sheet, first_row, second_names, "Назва"),
    )


def _sections(settings):
    """{таблиця: sb.Section} - усі таблиці книги (крім номерів документів) з
    даними settings."""
    references = reference_sheet_rows(settings["references"])
    group_names = tuple(dict.fromkeys(row["group"] for row in settings["references"]))
    # У колонці "Підстави" - випадний список груп підстав.
    point_columns = tuple(
        replace(column, choices=group_names) if column.key == "grounds" else column for column in POINT_BLOCK_COLUMNS
    )
    not_paid = settings.get("not_paid_exceptions")

    def table(name, columns, rows, **options):
        return sb.Section(name, TABLE_HINTS[name], columns, _without_row_numbers(rows), **options)

    def texts(name, settings_list, values, widths):
        return sb.Section(name, TABLE_HINTS[name], settings=settings_list, values=values, widths=widths, wrap_values=True)

    return {
        LOG_WAR_SHEET: table(LOG_WAR_SHEET, _OWN_REFERENCE_COLUMNS, references[LOG_WAR_SHEET]),
        BN_SHEET: table(BN_SHEET, _OWN_REFERENCE_COLUMNS, references[BN_SHEET]),
        HIGHER_REFERENCES_SHEET: table(HIGHER_REFERENCES_SHEET, GROUP_REFERENCE_COLUMNS, references[HIGHER_REFERENCES_SHEET],
                                       band_by="group"),
        OTHER_REFERENCES_SHEET: table(OTHER_REFERENCES_SHEET, GROUP_REFERENCE_COLUMNS, references[OTHER_REFERENCES_SHEET],
                                      band_by="group"),
        CHANGES_SHEET: table(CHANGES_SHEET, CHANGES_COLUMNS, settings["changes_orders"]),
        POINTS_SHEET: table(POINTS_SHEET, point_columns, point_block_rows(settings["points"], settings["categories"])),
        COMMANDER_POINTS_SHEET: table(COMMANDER_POINTS_SHEET, point_columns,
                                      point_block_rows(settings["commander_points"], settings["commander_categories"])),
        NOT_PAID_EXCEPTIONS_SHEET: table(NOT_PAID_EXCEPTIONS_SHEET, NOT_PAID_EXCEPTION_COLUMNS,
                                         list(DEFAULT_NOT_PAID_EXCEPTIONS if not_paid is None else not_paid)),
        # Колонки аркуша "Тексти рапорту" спільні: "Назва" - під "Пункт",
        # "Значення" й "Пояснення" - під текстами двох рапортів.
        SECTION_TEXTS_SHEET: table(SECTION_TEXTS_SHEET, SECTION_TEXT_COLUMNS, settings["section_texts"]),
        REPORT_TEXTS_SHEET: texts(REPORT_TEXTS_SHEET, REPORT_TEXT_SETTINGS, settings["report_texts"], (26, 80, 80)),
        SUBDIVISION_TEXTS_SHEET: table(SUBDIVISION_TEXTS_SHEET, SUBDIVISION_TEXT_COLUMNS,
                                       [{**row, "variant": text_variant(row)} for row in settings["subdivision_texts"]],
                                       band_by="variant"),
        TASK_TEXTS_SHEET: texts(TASK_TEXTS_SHEET, TASK_TEXT_SETTINGS, settings["task_texts"], (24, 75, 75)),
        TASK_VARIANTS_SHEET: table(TASK_VARIANTS_SHEET, TASK_VARIANT_COLUMNS, settings["task_variants"], band_by="variant"),
        ALWAYS_IN_BR_SHEET: table(ALWAYS_IN_BR_SHEET, ALWAYS_IN_BR_COLUMNS, settings.get("always_in_br") or []),
        POSITIONS_SHEET: _positions_section(settings.get("positions") or []),
        ACQUAINTANCE_PEOPLE_SHEET: table(ACQUAINTANCE_PEOPLE_SHEET, ACQUAINTANCE_PEOPLE_COLUMNS,
                                         settings.get("acquaintance_people") or []),
        ACQUAINTANCE_TEXTS_SHEET: texts(ACQUAINTANCE_TEXTS_SHEET, ACQUAINTANCE_TEXT_SETTINGS,
                                        build_acquaintance_texts(settings), (30, 60, 60)),
        LANTERN_SHEET: texts(LANTERN_SHEET, LANTERN_TEXT_SETTINGS, build_lantern_texts(settings), (30, 60, 60)),
        TVO_SHEET: texts(TVO_SHEET, TVO_TEXT_SETTINGS, build_tvo_texts(settings), (30, 60, 60)),
        GENERAL_SHEET: sb.Section(GENERAL_SHEET, TABLE_HINTS[GENERAL_SHEET], settings=GENERAL_SETTINGS,
                                  values=settings["general"]),
        SUBDIVISIONS_SHEET: table(SUBDIVISIONS_SHEET, SUBDIVISION_COLUMNS, settings["subdivisions"]),
        APPROVALS_SHEET: table(APPROVALS_SHEET, APPROVAL_COLUMNS, settings.get("approvals", [])),
        ENTRY_EXIT_TEXTS_SHEET: texts(ENTRY_EXIT_TEXTS_SHEET, ENTRY_EXIT_TEXT_SETTINGS, build_entry_exit_texts(settings),
                                      (30, 90, 60)),
        ENTRY_EXIT_PLACES_SHEET: table(ENTRY_EXIT_PLACES_SHEET, ENTRY_EXIT_PLACE_COLUMNS,
                                       _entry_exit_rows(settings, "entry_exit_places", DEFAULT_ENTRY_EXIT_PLACES)),
        ENTRY_EXIT_STATUSES_SHEET: table(ENTRY_EXIT_STATUSES_SHEET, ENTRY_EXIT_STATUS_COLUMNS,
                                         _entry_exit_rows(settings, "entry_exit_statuses", DEFAULT_ENTRY_EXIT_STATUSES)),
        ENTRY_EXIT_RECIPIENTS_SHEET: table(ENTRY_EXIT_RECIPIENTS_SHEET, ENTRY_EXIT_RECIPIENT_COLUMNS,
                                           settings.get("entry_exit_recipients") or []),
    }


def _first_sentence(hint):
    """Опис таблиці на аркуші "Інструкція" - початок її підказки (до першої
    крапки чи двокрапки)."""
    return hint.split(". ")[0].split(": ")[0].rstrip(".") + "."


def _write_instructions(workbook):
    contents = [(NUMBERS_SHEET, sb.TAB_MONTHLY, [(None, _first_sentence(NUMBERS_HINT))])]
    contents.extend(
        (sheet_name, color, [(table, _first_sentence(TABLE_HINTS[table])) for table in tables])
        for sheet_name, _title, _hint, color, tables, _frozen in BOOK_SHEETS
    )
    sb.write_instructions(workbook, INSTRUCTIONS_TITLE, INSTRUCTIONS_INTRO, INSTRUCTIONS_TASKS, contents, INSTRUCTIONS_TIPS)


def write_settings(path, settings):
    """Словник налаштувань -> нова книга path (наявний файл замінюється)."""
    sections = _sections(settings)
    workbook = sb.new_workbook()
    _write_numbers_sheet(workbook, settings["numbers"])
    for sheet_name, title, hint, color, tables, frozen in BOOK_SHEETS:
        sb.write_sections(workbook, sheet_name, [sections[table] for table in tables], title=title, hint=hint,
                          tab_color=color, frozen_columns=frozen)
    _write_instructions(workbook)
    sb.save_workbook(workbook, path)


# ---------------------------------------------------------------- для constants.py


def _strip_row_numbers(value):
    if isinstance(value, dict):
        return {key: _strip_row_numbers(item) for key, item in value.items() if key != "_row"}
    if isinstance(value, (list, tuple)):
        return [_strip_row_numbers(item) for item in value]
    return value


def _layout_view(settings):
    """settings без номерів рядків і в тому порядку, у якому write_settings
    розкладає підстави й пункти по таблицях: так порівнюються дані книги до й
    після переписування (номери рядків і порядок груп підстав змінюються)."""
    view = _strip_row_numbers(settings)
    view["references"] = reference_sheet_rows(view["references"])
    for points, categories in (("points", "categories"), ("commander_points", "commander_categories")):
        view[points] = point_block_rows(view.pop(points), view.pop(categories))
    if view.get("not_paid_exceptions") is None:
        view["not_paid_exceptions"] = _strip_row_numbers(list(DEFAULT_NOT_PAID_EXCEPTIONS))
    view.setdefault("approvals", [])
    view["always_in_br"] = view.get("always_in_br") or []
    view["subdivision_texts"] = [{**row, "variant": text_variant(row)} for row in view.get("subdivision_texts") or []]
    # Порожніх клітинок і порожніх колонок назв (вільна колонка) ніби немає.
    view["positions"] = [{**row, "names": {header: name for header, name in row["names"].items() if name}}
                         for row in view.get("positions") or []]
    view["acquaintance_people"] = [{key: row.get(key) for key in ("short", "position", "rank", "pib", "tvo")}
                                   for row in view.get("acquaintance_people") or []]
    view["acquaintance_texts"] = build_acquaintance_texts(view)
    view["tvo_texts"] = build_tvo_texts(view)
    view["lantern_texts"] = build_lantern_texts(view)
    view["entry_exit_texts"] = build_entry_exit_texts(view)
    for key, defaults in (("entry_exit_places", DEFAULT_ENTRY_EXIT_PLACES),
                          ("entry_exit_statuses", DEFAULT_ENTRY_EXIT_STATUSES)):
        view[key] = _strip_row_numbers(_entry_exit_rows(view, key, defaults))
    for row in view["entry_exit_statuses"]:
        row["from_text"] = row.get("from_text") or ""  # колонки ще немає - порожньо
    view["entry_exit_recipients"] = view.get("entry_exit_recipients") or []
    # Номери "вхід вихід" порожні, поки колонки немає й поки вона порожня.
    numbers = view.get("numbers", {})
    if not any(row.get("бат") for row in numbers.get(ENTRY_EXIT, [])):
        numbers.pop(ENTRY_EXIT, None)
    return view


# Таблиці, що з'явилися пізніше на аркуші, який у книзі вже є: такий аркуш
# переписується на місці з даними з книги (add_sheets_in_place) - мовчки й без
# копії, як і цілий новий аркуш.
TABLES_ADDED_LATER = frozenset({ALWAYS_IN_BR_SHEET, ENTRY_EXIT_RECIPIENTS_SHEET})


def _absent_book_sheets(settings_path, missing):
    """Назви аркушів BOOK_SHEETS, які можна дописати чи переписати на місці:
    аркуша немає зовсім (напр. "Погодження", що з'явився пізніше за книгу) чи
    на ньому бракує лише таблиць TABLES_ADDED_LATER, а власних таблиць
    користувача (смуг, яких програма не знає) там немає. None - якщо так не
    покрити всі відсутні таблиці missing."""
    book_sheets = {sheet_name for sheet_name, *_rest in BOOK_SHEETS}
    with sb.open_for_reading(settings_path) as workbook:
        sheets = set()
        for sheet_name, table in missing:
            if sheet_name not in book_sheets:
                return None
            if sb.find_sheet(workbook, sheet_name) is not None and table not in TABLES_ADDED_LATER:
                return None
            sheets.add(sheet_name)
        existing = {sheet_name for sheet_name in sheets if sb.find_sheet(workbook, sheet_name) is not None}
    if existing and any(sheet_name in existing for sheet_name, _band in sb.unknown_bands(settings_path, BOOK_TABLES)):
        return None
    return sheets or None


def _place_after_previous_book_sheet(workbook, sheet):
    """Новий аркуш - одразу після попереднього за BOOK_SHEETS аркуша книги
    (так само, як його поставив би write_settings), а не в кінці."""
    order = [sheet_name for sheet_name, *_rest in BOOK_SHEETS]
    previous = [sb.find_sheet(workbook, name) for name in order[:order.index(sheet.title)]]
    positions = [workbook.worksheets.index(found) for found in previous if found is not None]
    if positions:
        workbook.move_sheet(sheet, offset=max(positions) + 1 - workbook.worksheets.index(sheet))


def _rebuild_instructions(workbook):
    """Аркуш "Інструкція" наново - з посиланнями й на новий аркуш. Посилання
    ведуть на смугу таблиці: для аркушів, яких write_sections у цій книзі не
    писав, рядок смуги шукається в самій книзі."""
    existing = sb.find_sheet(workbook, sb.INSTRUCTIONS_SHEET)
    if existing is not None:
        workbook.remove(existing)
    registry = getattr(workbook, "_settings_sections", None)
    if registry is None:
        registry = workbook._settings_sections = {}
    for sheet_name, table in BOOK_TABLES:
        key = (sb.normalize_name(sheet_name), sb.normalize_name(table or ""))
        located = sb.locate_table(workbook, sheet_name, table) if table else None
        if key not in registry and located is not None:
            registry[key] = located[2] - 1
    _write_instructions(workbook)


def _restore_bytes(path, content):
    directory = os.path.dirname(os.path.abspath(path))
    handle, temp_path = tempfile.mkstemp(prefix=".~", suffix=".xlsx", dir=directory)
    with os.fdopen(handle, "wb") as temp_file:
        temp_file.write(content)
    os.replace(temp_path, path)


def _read_back(settings_path, settings, original):
    """Налаштування щойно записаної книги. Вони мають бути ті самі, що й settings, -
    інакше колишня книга (байти original) повертається і SettingsError."""
    try:
        updated = read_settings(settings_path)
    except sb.SettingsError:
        updated = None
    if updated is None or _layout_view(updated) != _layout_view(settings):
        _restore_bytes(settings_path, original)
        raise sb.SettingsError(f"{settings_path}: дописана книга не збіглася з колишньою - колишню повернуто.")
    return updated


def add_sheets_in_place(settings_path, settings, sheet_names):
    """Дописує в наявну книгу аркуші sheet_names (з BOOK_SHEETS, з даними
    settings; аркуш, що вже є, переписується - напр. щоб на ньому з'явилась
    таблиця з TABLES_ADDED_LATER) і оновлює "Інструкцію", не переписуючи решту
    книги: без копії "(до оновлення)" і без повідомлення. Записана книга,
    прочитана назад, має дати ті самі налаштування - інакше колишня книга
    повертається (з пам'яті, не з файлу-копії) і SettingsError. Повертає
    налаштування з книги."""
    with open(settings_path, "rb") as original_file:
        original = original_file.read()
    sections = _sections(settings)
    workbook = sb.load_editable(settings_path)
    for sheet_name, title, hint, color, tables, frozen in BOOK_SHEETS:
        if sheet_name in sheet_names:
            existing = sb.find_sheet(workbook, sheet_name)
            if existing is not None:
                workbook.remove(existing)
            sheet = sb.write_sections(workbook, sheet_name, [sections[table] for table in tables], title=title,
                                      hint=hint, tab_color=color, frozen_columns=frozen)
            _place_after_previous_book_sheet(workbook, sheet)
    _rebuild_instructions(workbook)
    sb.save_workbook(workbook, settings_path)
    return _read_back(settings_path, settings, original)


def _upgrade_layout(settings_path, settings):
    """Книга не в теперішньому вигляді (кожна таблиця - на власному аркуші,
    приховані аркуші, немає таблиці "Винятки невиплати") один раз
    переписується в теперішній: ті самі дані, відсутні винятки невиплати -
    початкові. Копія колишньої книги лишається поруч ("... (до
    оновлення).xlsx"); якщо переписана книга, прочитана назад, у чомусь не
    збіглася - колишня повертається на місце. Книга відкрита в Excel - спроба
    при наступному запуску. Повертає налаштування (після переписування - з
    номерами рядків нової книги).

    Бракує лише цілих аркушів, що з'явилися пізніше (напр. "Погодження"), -
    вони дописуються в наявну книгу мовчки, без переписування й без копії
    (add_sheets_in_place)."""
    # Таблицю "Коли діє ТВО" дописує _upgrade_acquaintance_tvo (на місці, без
    # копії); не вдалося - вона вже сказала, книгу через це не переписувати.
    missing = [(sheet_name, table) for sheet_name, table in sb.missing_tables(settings_path, BOOK_TABLES)
               if table != TVO_SHEET]
    if not missing:
        return settings
    absent_sheets = _absent_book_sheets(settings_path, missing)
    if absent_sheets:
        try:
            return add_sheets_in_place(settings_path, settings, absent_sheets)
        except (sb.SettingsError, OSError) as error:
            print_yellow(f"Аркуш {', '.join(sorted(absent_sheets))} у {settings_path} не додано ({error}) - спробую при "
                         "наступному запуску.")
            return settings
    # Таблиця, якої програма не знає (назву змінено), при переписуванні зникла б
    # разом з даними - тоді книга не переписується (sb.check_before_rewrite).
    if not sb.check_before_rewrite(settings_path, missing, sb.unknown_bands(settings_path, BOOK_TABLES)):
        return settings
    # Копія, що лишилась від попереднього оновлення, не перезаписується.
    backup = sb.free_backup_path(settings_path)
    try:
        shutil.copy2(settings_path, backup)
        # Запис атомарний (sb.save_workbook): не вдався - книга та сама.
        write_settings(settings_path, settings)
    except (sb.SettingsError, OSError) as error:
        print_yellow(f"Вигляд {settings_path} не оновлено ({error}) - спробую при наступному запуску.")
        return settings
    try:
        upgraded = read_settings(settings_path)
    except sb.SettingsError:
        upgraded = None
    if upgraded is None or _layout_view(upgraded) != _layout_view(settings):
        os.replace(backup, settings_path)
        print_yellow(f"{settings_path}: оновлена книга не збіглася з колишньою - колишню повернуто, вигляд не змінено.")
        return settings
    print_green(
        f"{settings_path}: книгу переведено на новий вигляд (кілька таблиць на аркуші, без прихованих аркушів; дані ті "
        f"самі). Копія колишньої - {backup}."
    )
    return upgraded


def _add_subdivision_category_column(settings_path, settings):
    """Книга без колонки "Категорія в рапорті" (створена до її появи) -
    порожня колонка дописується в таблицю "Підрозділи" на місці, мовчки й без
    копії, щоб її було видно і можна було заповнити. Записана книга, прочитана
    назад, має дати ті самі налаштування - інакше колишня повертається. Книга
    відкрита в Excel - спроба при наступному запуску."""
    with sb.open_for_reading(settings_path) as workbook:
        if _has_subdivision_category_column(workbook):
            return settings
    with open(settings_path, "rb") as original_file:
        original = original_file.read()
    sheet_name, section, legacy = _where(SUBDIVISIONS_SHEET)
    try:
        # Запис атомарний (sb.save_workbook): не вдався - книга та сама.
        sb.add_table_column(settings_path, sheet_name, SUBDIVISION_COLUMNS, "report_category",
                            section=section, legacy_sheet=legacy)
    except (sb.SettingsError, OSError) as error:
        print_yellow(f"Колонку «Категорія в рапорті» в {settings_path} не додано ({error}) - спробую при наступному "
                     "запуску.")
        return settings
    try:
        updated = read_settings(settings_path)
    except sb.SettingsError:
        updated = None
    if updated is None or _layout_view(updated) != _layout_view(settings):
        _restore_bytes(settings_path, original)
        print_yellow(f"{settings_path}: книга з колонкою «Категорія в рапорті» не збіглася з колишньою - колишню "
                     "повернуто.")
        return settings
    return updated


def _has_subdivision_text_variant_column(workbook):
    """Чи є в таблиці "Тексти підрозділів" колонка "Варіант"."""
    sheet_name, section, legacy = _where(SUBDIVISION_TEXTS_SHEET)
    keys = sb.table_column_keys(workbook, sheet_name, SUBDIVISION_TEXT_COLUMNS, section=section, legacy_sheet=legacy)
    return "variant" in keys


def _add_subdivision_text_variant_column(settings_path, settings):
    """Таблиця "Тексти підрозділів" без колонки "Варіант" (книга, створена до
    варіантів ЩОДЕННА) - аркуш переписується на місці, мовчки й без копії, з
    варіантом 1 у кожному рядку, щоб колонку було видно і можна було дописати
    варіанти. Книга відкрита в Excel чи не вийшло - при наступному запуску (до
    того всі абзаци - варіант 1)."""
    sheet_name, section, legacy = _where(SUBDIVISION_TEXTS_SHEET)
    with sb.open_for_reading(settings_path) as workbook:
        if not sb.has_table(workbook, sheet_name, section, legacy) or _has_subdivision_text_variant_column(workbook):
            return settings
    if _open_in_excel(settings_path):
        return settings
    try:
        return add_sheets_in_place(settings_path, settings, {TASKS_BOOK_SHEET})
    except (sb.SettingsError, OSError):
        return settings


# Початок колишнього пояснення таблиці "Позиції підрозділів" (у позиції була одна назва).
_FORMER_POSITIONS_HINT = "Позиції підрозділів: тип і назва."


def _add_next_position_names(settings_path, settings):
    """У таблиці "Позиції підрозділів" завжди є вільна колонка назв
    (NEXT_POSITION_NAMES_HEADER): немає (книга, створена до неї, чи колонку вже
    зайняло перейменування) - дописується праворуч, а колишнє пояснення під
    назвою таблиці замінюється новим: на місці, мовчки й без копії, решта аркуша
    лишається як є. Книга відкрита в Excel чи не вийшло - при наступному запуску."""
    rows = settings.get("positions") or []
    if not rows or NEXT_POSITION_NAMES_HEADER in rows[0]["names"] or _open_in_excel(settings_path):
        return settings
    sheet_name, section, legacy = _where(POSITIONS_SHEET)
    column = _position_names_column(NEXT_POSITION_NAMES_HEADER)
    with open(settings_path, "rb") as original_file:
        original = original_file.read()
    try:
        workbook = sb.load_editable(settings_path)
        sb.append_table_column(workbook, sheet_name, (*POSITION_COLUMNS, column), column.key, section=section, legacy_sheet=legacy)
        if (_table_hint(workbook, POSITIONS_SHEET) or "").startswith(_FORMER_POSITIONS_HINT):
            sb.set_table_hint(workbook, sheet_name, section, TABLE_HINTS[POSITIONS_SHEET])
            if sb.find_sheet(workbook, sb.INSTRUCTIONS_SHEET) is not None:
                _rebuild_instructions(workbook)
        sb.save_workbook(workbook, settings_path)
        return _read_back(settings_path, settings, original)
    except (sb.SettingsError, OSError):
        return settings


def _add_entry_exit_number_column(settings_path, settings):
    """Аркуш "Номери документів" без колонки "Вхід/вихід бат №" (книга,
    створена до появи БР "вхід вихід") - порожня колонка дописується праворуч
    на місці, мовчки й без копії, як і "Категорія в рапорті"
    (_add_subdivision_category_column)."""
    column = NUMBER_TABLES[ENTRY_EXIT][0][1]
    with sb.open_for_reading(settings_path) as workbook:
        if sb.find_sheet(workbook, NUMBERS_SHEET) is None:
            return settings
        if column.key in sb.table_column_keys(workbook, NUMBERS_SHEET, NUMBER_COLUMNS):
            return settings
    with open(settings_path, "rb") as original_file:
        original = original_file.read()
    try:
        sb.add_table_column(settings_path, NUMBERS_SHEET, NUMBER_COLUMNS, column.key)
    except (sb.SettingsError, OSError) as error:
        print_yellow(f"Колонку «{column.header}» в {settings_path} не додано ({error}) - спробую при наступному запуску.")
        return settings
    try:
        updated = read_settings(settings_path)
    except sb.SettingsError:
        updated = None
    if updated is None or _layout_view(updated) != _layout_view(settings):
        _restore_bytes(settings_path, original)
        print_yellow(f"{settings_path}: книга з колонкою «{column.header}» не збіглася з колишньою - колишню повернуто.")
        return settings
    return updated


def _add_missing_general_settings(settings_path, settings):
    """Книга без рядків GENERAL_SETTINGS_ADDED_LATER (напр. "Населений пункт
    КСП" - колись питання в терміналі) - рядки дописуються в таблицю "Загальні"
    на місці, мовчки й без копії (наступні таблиці аркуша зсуваються вниз,
    "Інструкція" оновлюється), порожніми - щоб їх було видно й можна було
    заповнити. Записана книга, прочитана назад, має дати ті самі налаштування -
    інакше колишня повертається. Книга відкрита в Excel - спроба при
    наступному запуску."""
    sheet_name, section, legacy = _where(GENERAL_SHEET)
    with sb.open_for_reading(settings_path) as workbook:
        present = sb.read_key_values(workbook, sheet_name, section=section, legacy_sheet=legacy)
    missing = [setting for setting in GENERAL_SETTINGS if setting.key in GENERAL_SETTINGS_ADDED_LATER and setting.key not in present]
    if not missing:
        return settings
    with open(settings_path, "rb") as original_file:
        original = original_file.read()
    try:
        workbook = sb.load_editable(settings_path)
        sb.add_settings_rows(workbook, sheet_name, missing, section=section, legacy_sheet=legacy)
        if sb.find_sheet(workbook, sb.INSTRUCTIONS_SHEET) is not None:
            _rebuild_instructions(workbook)
        # Запис атомарний (sb.save_workbook): не вдався - книга та сама.
        sb.save_workbook(workbook, settings_path)
    except (sb.SettingsError, OSError) as error:
        print_yellow(f"Рядки {', '.join(f'«{setting.label}»' for setting in missing)} в {settings_path} не додано "
                     f"({error}) - спробую при наступному запуску.")
        return settings
    try:
        updated = read_settings(settings_path)
    except sb.SettingsError:
        updated = None
    if updated is None or _layout_view(updated) != _layout_view(settings):
        _restore_bytes(settings_path, original)
        print_yellow(f"{settings_path}: книга з новими рядками таблиці «Загальні» не збіглася з колишньою - колишню повернуто.")
        return settings
    return updated


def _with_tvo_mark(row):
    """Рядок колишньої таблиці "Хто ознайомлюється" в теперішньому вигляді:
    ТВО (колонка "ТВО" = Так) - рядок з колишніми "ТВО з/по" чи з посадою, що
    починається з "ТВО" (напр. "ТВО командира 1 рмп")."""
    position = str(row.get("position") or "")
    tvo = row.get("tvo")
    if tvo is None and (row.get("tvo_from") or row.get("tvo_to") or position.strip().casefold().startswith("тво")):
        tvo = True
    return {**{key: row.get(key) or "" for key in ("short", "position", "rank", "pib")}, "tvo": tvo,
            "_row": row.get("_row")}


def _open_in_excel(path):
    """Чи книгу path зараз відкрито в Excel (поруч його файл-замок "~$...")."""
    folder, name = os.path.split(os.path.abspath(path))
    return os.path.exists(os.path.join(folder, "~$" + name))


def _table_hint(workbook, table):
    """Пояснення під смугою таблиці table у книзі (None - таблиці немає чи вона
    на колишньому окремому аркуші без смуг: таку книгу _upgrade_layout однаково
    переписує цілком)."""
    located = sb.locate_table(workbook, *_where(table))
    if located is None:
        return None
    sheet, _label, first_row, _last_row = located
    if not sb._bands(sheet):
        return None
    cells = next(sheet.iter_rows(min_row=first_row, max_row=first_row, max_col=1, values_only=True), (None,))
    return " ".join(str(cells[0] or "").split())


def _upgrade_acquaintance_tvo(settings_path, settings):
    """Таблиця "Хто ознайомлюється" з колишніми колонками "ТВО з/по" чи без
    колонки "ТВО", або немає таблиці "Коли діє ТВО" - аркуш "Доведення"
    переписується на місці, мовчки й без копії: колонка "ТВО" = Так рядкам ТВО
    (_with_tvo_mark), таблиця "Коли діє ТВО" - з початковими статусами. Книга
    відкрита в Excel - цього разу лише в пам'яті, у книзі - при наступному запуску.
    Змінилось лише пояснення правила ТВО (TABLE_HINTS) - аркуш переписується теж
    мовчки, а не вийшло - наступного разу, без повідомлення (дані ті самі)."""
    sheet_name, section, legacy = _where(ACQUAINTANCE_PEOPLE_SHEET)
    with sb.open_for_reading(settings_path) as workbook:
        if not sb.has_table(workbook, sheet_name, section, legacy):
            return settings
        keys = sb.table_column_keys(workbook, sheet_name, FORMER_ACQUAINTANCE_PEOPLE_COLUMNS, section=section,
                                    legacy_sheet=legacy)
        former = keys & {"tvo_from", "tvo_to"}
        rows = _rows(workbook, ACQUAINTANCE_PEOPLE_SHEET, FORMER_ACQUAINTANCE_PEOPLE_COLUMNS) if former else None
        has_tvo_table = sb.has_table(workbook, *_where(TVO_SHEET))
        hint = _table_hint(workbook, ACQUAINTANCE_PEOPLE_SHEET)
    if "tvo" in keys and not former and has_tvo_table:
        if hint in (None, " ".join(TABLE_HINTS[ACQUAINTANCE_PEOPLE_SHEET].split())) or _open_in_excel(settings_path):
            return settings
        try:
            return add_sheets_in_place(settings_path, settings, {ACQUAINTANCE_BOOK_SHEET})
        except (sb.SettingsError, OSError):
            return settings
    converted = dict(settings)
    if "tvo" not in keys:
        converted["acquaintance_people"] = [_with_tvo_mark(row) for row in rows or settings["acquaintance_people"]]
    try:
        return add_sheets_in_place(settings_path, converted, {ACQUAINTANCE_BOOK_SHEET})
    except (sb.SettingsError, OSError) as error:
        print_yellow(f"Колонку «ТВО» і таблицю «Коли діє ТВО» в {settings_path} не додано ({error}) - спробую при "
                     "наступному запуску.")
        return converted


def _update_former_entry_exit_texts_in_book(settings_path, settings):
    """Колишній початковий текст таблиці "Тексти вхід/вихід"
    (FORMER_ENTRY_EXIT_TEXTS) - новий у книзі на місці, мовчки й без копії.
    Книга відкрита в Excel чи не вийшло - цього разу лише в пам'яті
    (build_entry_exit_texts), у книзі - при наступному запуску."""
    texts = settings.get("entry_exit_texts") or {}
    if not any(_is_former_entry_exit_text(key, texts.get(key)) for key in FORMER_ENTRY_EXIT_TEXTS):
        return settings
    if _open_in_excel(settings_path):
        return settings
    try:
        return add_sheets_in_place(settings_path, settings, {ENTRY_EXIT_BOOK_SHEET})
    except (sb.SettingsError, OSError):
        return settings


def _split_former_positions_in_book(settings_path, settings):
    """Тексти підрозділів з колишнім {позиції} - на написи за типами ({ПВ},
    {ГБ} ...) у книзі на місці, мовчки й без копії (аркуш "БР і ЗАВДАННЯ").
    Книга відкрита в Excel - цього разу заміна лише в пам'яті (документи ті
    самі), у книзі - при наступному запуску."""
    converted, changed = split_former_positions(settings)
    if not changed:
        return settings
    try:
        return add_sheets_in_place(settings_path, converted, {TASKS_BOOK_SHEET})
    except (sb.SettingsError, OSError) as error:
        print_yellow(f"Тексти підрозділів у {settings_path} не оновлено ({error}) - спробую при наступному запуску.")
        return converted


# Правила виплат за наказом 260, що з'явились, коли книги вже були в роботі
# (рішення користувача 22.12.2026) - payment_rule_updates:
# - рапорт командира/ТВО - ті самі пункти лікування й спецконтингенту, що й
#   рапорт на особовий склад, арешт у "NOT_PAID" і тексти цих пунктів: без
#   них такі дні командира не оплачувались і не показувались;
# - пункт 50 (пункти управління) - у рапорті, якщо 50 трапиться в ОБЛІК.
# Усе це - один раз, книзі колишнього вигляду (_of_the_former_kind): далі
# пункти й прапорці - вибір користувача (вимкнений згодом пункт 50 чи
# видалений пункт рапорту командира так і лишаються). Щоразу дописуються лише
# порожні тексти пунктів рапорту командира: без них цей рапорт зупиняється.
# "ДТЛ" і "100_ДТЛ" - те саме довготривале лікування (рішення користувача
# 31.12.2026): обидва належать пункту "100_ДТЛ" і з "10_МЕД" не пов'язані,
# тож програма категорії ДТЛ між пунктами не переносить.
_DTL_POINT = "100_ДТЛ"
_MED_POINT = "10_МЕД"
_COMMAND_POST_POINT = "50"
_COMMAND_POST_GENERAL_FROM = "100"
_ARREST_NAMES = frozenset({"АРЕШТ", "АРШТ"})
_ARREST_CATEGORY = "Арешт|арешт|арештований"
_COMMANDER_POINTS_ADDED_LATER = (_MED_POINT, "100_ВПБП", _DTL_POINT, "100_СПЕЦКОНТИНГЕНТ")
_COMMANDER_PERIOD = "за період з {start_date_day} {manth} по {end_date_day} {manth} {year} року, а саме:"
COMMANDER_SECTION_TEXTS_ADDED_LATER = {
    _MED_POINT: (
        "{amount} гривень – за час лікування, проходження військово-лікарської комісії, звільнення від виконання "
        "службових обов’язків у зв’язку з хворобою (у розрахунку на місяць пропорційно часу лікування, проходження "
        "військово-лікарської комісії, звільнення від виконання службових обов’язків у зв’язку з хворобою) "
        + _COMMANDER_PERIOD
    ),
    "100_БПШП": (
        "{amount} гривень – за період перебування на стаціонарному лікуванні в закладах охорони здоров’я (у тому числі "
        "закордонних), включаючи час переміщення з одного лікарняного закладу до іншого, у зв’язку з пораненням "
        "(контузією, травмою або каліцтвом), отриманим під час виконання бойових завдань (у розрахунку на місяць "
        "пропорційно часу перебування у лікарняному закладі) " + _COMMANDER_PERIOD
    ),
    "100_ВПБП": (
        "{amount} гривень – за час перебування у відпустці для лікування після тяжкого поранення (контузії, травми, "
        "каліцтва), пов’язаного із захистом Батьківщини, за висновком (постановою) військово-лікарської "
        "(лікарсько-експертної) комісії " + _COMMANDER_PERIOD
    ),
    _DTL_POINT: (
        "{amount} гривень – на підставі висновку військово-лікарської комісії про потребу в тривалому лікуванні після "
        "4-х місяців безперервного лікування в лікарняних закладах (у тому числі закордонних) у зв’язку з пораненням "
        "(контузією, травмою або каліцтвом), отриманим під час виконання бойових завдань, а також перебування у "
        "відпустці за станом здоров’я (з розрахунку на місяць пропорційно часу перебування в лікувальних закладах або "
        "у відпустці) " + _COMMANDER_PERIOD
    ),
    "100_СПЕЦКОНТИНГЕНТ": (
        "{amount} гривень – за час перебування в полоні (крім добровільної здачі в полон), інтернування в нейтральних "
        "державах чи безвісної відсутності " + _COMMANDER_PERIOD
    ),
}
_CATEGORY_ROW_KEYS = ("point", "category", "grounds", "exclude_general", *_CATEGORY_FLAGS, "column")


def _point_of(row):
    return str(point_key(row["point"]))


def _category_names(row):
    return {name.strip().upper() for name in str(row["category"]).split("|")}


def _category_copy(row, **changes):
    """Рядок категорії так, як його повертає read_settings (без номера рядка)."""
    return {**{key: (list(row[key]) if isinstance(row[key], list) else row[key]) for key in _CATEGORY_ROW_KEYS}, **changes}


def _insert_after_point(rows, point, new_rows):
    """rows з new_rows одразу після останнього рядка пункту point (немає - у кінці)."""
    last = max((index for index, row in enumerate(rows) if _point_of(row) == point), default=len(rows) - 1)
    return [*rows[:last + 1], *new_rows, *rows[last + 1:]]


def _of_the_former_kind(settings):
    """Книга, записана до правил виплат 22.12.2026: у рапорті командира/ТВО ще
    немає жодного з пунктів _COMMANDER_POINTS_ADDED_LATER."""
    commander = (*settings["commander_points"], *settings["commander_categories"])
    return not {_point_of(row) for row in commander} & set(_COMMANDER_POINTS_ADDED_LATER)


def _add_commander_points(settings):
    """Пункти _COMMANDER_POINTS_ADDED_LATER, яких у рапорті командира/ТВО ще
    немає, - з тими самими підставами й категоріями, що в рапорті на особовий
    склад (перед "NOT_PAID"), і арешт у "NOT_PAID" командира."""
    points, categories = list(settings["commander_points"]), list(settings["commander_categories"])
    present = {_point_of(row) for row in (*points, *categories)}
    added = []
    for point in _COMMANDER_POINTS_ADDED_LATER:
        main_point = next((row for row in settings["points"] if _point_of(row) == point), None)
        main_categories = [row for row in settings["categories"] if _point_of(row) == point]
        if point in present or main_point is None or not main_categories:
            continue
        before = next((index for index, row in enumerate(points) if _point_of(row) == "NOT_PAID"), len(points))
        points.insert(before, {"point": main_point["point"], "general": list(main_point["general"]),
                               "column": list(main_point["column"])})
        first_not_paid = next((index for index, row in enumerate(categories) if _point_of(row) == "NOT_PAID"), len(categories))
        categories[first_not_paid:first_not_paid] = [_category_copy(row) for row in main_categories]
        added.append(point)
    not_paid = [row for row in categories if _point_of(row) == "NOT_PAID"]
    if (not_paid or any(_point_of(row) == "NOT_PAID" for row in points)) and not any(
            _category_names(row) & _ARREST_NAMES for row in not_paid):
        main_arrest = next((row for row in settings["categories"]
                            if _point_of(row) == "NOT_PAID" and _category_names(row) & _ARREST_NAMES), None)
        arrest = _category_copy(main_arrest) if main_arrest else {
            "point": "NOT_PAID", "category": _ARREST_CATEGORY, "grounds": [], "exclude_general": "",
            **_CATEGORY_FLAGS, "generate_br": False, "column": []}
        categories = _insert_after_point(categories, "NOT_PAID", [arrest])
        added.append("арешт у NOT_PAID")
    if not added:
        return None
    settings["commander_points"], settings["commander_categories"] = points, categories
    return f"рапорт командира/ТВО: {', '.join(added)}"


def _enable_command_post_point(settings, points_key, categories_key, general_from=None):
    """Пункт 50: категорія "За замовчуванням" (без неї дні 50 не потрапляють у
    жодну категорію пункту) і "Включати в рапорт". general_from - пункт, чиї
    загальні підстави отримує пункт 50 без власних (у рапорті на особовий склад
    - ЖБД і БН, як у 100). Лише пункт, що ще не в рапорті."""
    categories = settings[categories_key]
    own = [row for row in categories if _point_of(row) == _COMMAND_POST_POINT]
    if not own or any(row["default"] and row["include_to_report"] for row in own):
        return False
    target = next((row for row in own if row["default"]), own[0])
    settings[categories_key] = [_category_copy(row, default=True, include_to_report=True) if row is target else row
                                for row in categories]
    source = next((row for row in settings[points_key] if _point_of(row) == general_from), None) if general_from else None
    if source is not None and source["general"]:
        settings[points_key] = [{**row, "general": list(source["general"])}
                                if _point_of(row) == _COMMAND_POST_POINT and not row["general"] else row
                                for row in settings[points_key]]
    return True


def _fill_commander_texts(settings):
    """Порожній текст пункту рапорту командира (COMMANDER_SECTION_TEXTS_ADDED_LATER)
    для пункту, що в цьому рапорті є: без тексту рапорт командира зупинявся."""
    commander = {_point_of(row) for row in (*settings["commander_points"], *settings["commander_categories"])}
    filled = []
    texts = []
    for row in settings["section_texts"]:
        point = _point_of(row)
        text = COMMANDER_SECTION_TEXTS_ADDED_LATER.get(point)
        if text and point in commander and not str(row.get("commander") or "").strip():
            row = {**row, "commander": text}
            filled.append(point)
        texts.append(row)
    if not filled:
        return None
    settings["section_texts"] = texts
    return f"тексти рапорту командира: {', '.join(filled)}"


def payment_rule_updates(settings):
    """(settings з правилами виплат, що з'явились пізніше - див. вище, [що
    змінено]). Вибір користувача, зроблений уже після цього (інша категорія,
    свій текст), лишається: змінюється лише колишній вигляд."""
    updated = {**settings}
    changes = []
    if _of_the_former_kind(updated):
        commander = _add_commander_points(updated)
        if commander:
            changes.append(commander)
        command_post = [_enable_command_post_point(updated, "points", "categories", _COMMAND_POST_GENERAL_FROM),
                        _enable_command_post_point(updated, "commander_points", "commander_categories")]
        if any(command_post):
            changes.append(f"пункт {_COMMAND_POST_POINT} - у рапорті")
    texts = _fill_commander_texts(updated)
    if texts:
        changes.append(texts)
    return (updated, changes) if changes else (settings, [])


def _update_payment_rules_in_book(settings_path, settings):
    """payment_rule_updates - у книзі на місці, мовчки й без копії (аркуші
    "Пункти рапорту" і "Тексти рапорту" переписуються з тими самими даними й
    новими правилами; прочитана назад книга має дати те саме - інакше колишня
    повертається). Власна таблиця користувача на цих аркушах, книга не в
    теперішньому вигляді чи відкрита в Excel - цього разу правила лише в
    пам'яті (виплати ті самі), у книзі - при наступному запуску."""
    updated, changes = payment_rule_updates(settings)
    if not changes:
        return settings
    sheets = {POINTS_BOOK_SHEET, TEXTS_BOOK_SHEET}
    try:
        if sb.missing_tables(settings_path, [(sheet, table) for sheet, table in BOOK_TABLES if sheet in sheets]):
            return updated
        if any(band[0] in sheets for band in sb.unknown_bands(settings_path, BOOK_TABLES)):
            print_yellow(f"{settings_path}: на аркушах «{POINTS_BOOK_SHEET}» / «{TEXTS_BOOK_SHEET}» є власні таблиці - "
                         f"нові правила виплат ({'; '.join(changes)}) діють, але в книгу їх не записано.")
            return updated
        return add_sheets_in_place(settings_path, updated, sheets)
    except (sb.SettingsError, OSError) as error:
        print_yellow(f"Правила виплат у {settings_path} не оновлено ({error}) - спробую при наступному запуску.")
        return updated


def load_settings(settings_path, legacy_json_path, project_dir):
    """Словник налаштувань для constants.py. Книги ще немає, а є колишній
    resources/data.json - спершу переносить його разом зі старими значеннями
    constants.py у книгу (utils/settings_migration.py); якщо книга збіглася з
    колишніми значеннями, data.json видаляється. Немає ні того, ні іншого, чи
    книга з помилкою - програма зупиняється з червоним поясненням, що зробити
    (sb.stop)."""
    if not os.path.isfile(settings_path):
        if legacy_json_path and os.path.isfile(legacy_json_path):
            from utils.settings_migration import migrate_legacy_settings

            if migrate_legacy_settings(settings_path, legacy_json_path, project_dir):
                print_green(
                    f"Налаштування перенесено з {legacy_json_path} і колишнього constants.py у {settings_path} без втрат, "
                    "data.json видалено. Далі редагуйте книгу Excel."
                )
        else:
            raise sb.stop(
                f"Немає файлу налаштувань {settings_path}.",
                ("Створіть зразок: python resources_example/generate_sample.py (з теки generator_br_and_report_for_money).",
                 "Впишіть у нього дані свого підрозділу.", "Запустіть програму ще раз."),
            )
    try:
        settings = read_settings(settings_path)
    except sb.SettingsError as error:
        raise sb.stop(f"У книзі налаштувань помилка:\n{error}", sb.fix_in_book_steps(settings_path)) from error
    settings = _add_subdivision_category_column(settings_path, settings)
    settings = _add_missing_general_settings(settings_path, settings)
    settings = _add_entry_exit_number_column(settings_path, settings)
    settings = _split_former_positions_in_book(settings_path, settings)
    settings = _update_former_entry_exit_texts_in_book(settings_path, settings)
    settings = _add_subdivision_text_variant_column(settings_path, settings)
    settings = _add_next_position_names(settings_path, settings)
    settings = _upgrade_acquaintance_tvo(settings_path, settings)
    settings = _upgrade_layout(settings_path, settings)
    settings = _update_payment_rules_in_book(settings_path, settings)
    if settings["not_paid_exceptions"] is None:
        # Книга, створена до появи цієї таблиці (колись - словник у
        # constants.py), яку не вдалося переписати: цього разу - початкові.
        settings["not_paid_exceptions"] = [dict(row) for row in DEFAULT_NOT_PAID_EXCEPTIONS]
    return settings


def build_constants_or_exit(settings, today, settings_path=sb.SETTINGS_FILE_NAME):
    """build_constants; помилка значення книги - червоне пояснення з кроками
    (sb.stop), а не трасування Python."""
    try:
        return build_constants(settings, today)
    except sb.SettingsError as error:
        raise sb.stop(f"У книзі налаштувань помилка:\n{error}", sb.fix_in_book_steps(settings_path)) from error
