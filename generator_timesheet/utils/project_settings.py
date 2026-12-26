"""Книга налаштувань табеля resources/НАЛАШТУВАННЯ.xlsx.

read_settings повертає словник ТІЄЇ САМОЇ форми, що й колишній
resources/data.json ("unit", "groups", "EXCLUDE_NAMES", "IGNORE_LISTS" ...),
тож constants.py перевіряє й розбирає його так само, як і раніше, а
write_settings записує такий словник у книгу (зразок, перенесення data.json).

Колишній data.json при першому запуску переноситься в книгу сам
(load_settings) і видаляється, якщо книга збігається з ним."""
import json
import os
import re
import shutil
from contextlib import contextmanager

from openpyxl.styles import PatternFill

from utils import default_statuses
from utils import settings_book as sb
from utils import status_rules as sr
from utils.logging_utils import print_green, print_red

GENERAL_SHEET = "Загальні"
SUBDIVISIONS_SHEET = "Підрозділи"
# Люди, яких правило "мінімум людей підрозділу на 30" не
# стосується. Колишня назва таблиці (книги, записані до цього правила, коли
# там був ліміт днів категорії 100) читається так само (TABLE_ALIASES), а її
# колонки "Днів" і "Колір" просто не читаються.
ON_30_EXCLUDED_SHEET = "Не входять у мінімум на 30"
LEGACY_ON_30_EXCLUDED_SHEET = "Ліміт категорії 100"
REVIEW_SHEET = "Без ручної перевірки"
ABSENT_SHEET = "Не подаються в БЧС"
IGNORE_SHEET = "Ігнорування розбіжностей"
# Колишня назва (книги, записані, коли в таблиці були лише книги addons):
# читається так само (TABLE_ALIASES), а при запуску перейменовується на місці
# (_rename_legacy_ignore_table).
LEGACY_IGNORE_SHEET = "Ігнорування addons"
TABLE_ALIASES = {ON_30_EXCLUDED_SHEET: (LEGACY_ON_30_EXCLUDED_SHEET,), IGNORE_SHEET: (LEGACY_IGNORE_SHEET,)}

UNIT_KEYS = ("SHORT_UNIT_BATTALION", "SHORT_UNIT_BRIGADE", "FULL_UNIT_BUT", "FULL_MILITARY_UNIT")

GENERAL_SETTINGS = (
    sb.Setting("SHORT_UNIT_BATTALION", label="Батальйон (скорочено)",
               note='Напр. "0 бат". Чотири назви підрозділу разом зі словом ролі ("командир", "начальник штабу") дають змогу впізнати рядок підпису наприкінці рапорту.'),
    sb.Setting("SHORT_UNIT_BRIGADE", label="Бригада (скорочено)", note='Напр. "00 обр".'),
    sb.Setting("FULL_UNIT_BUT", label="Батальйон (повна назва, родовий відмінок)",
               note='Напр. "0 батальйону" - заголовок Відомості РОП/ВОП.'),
    sb.Setting("FULL_MILITARY_UNIT", label="Військова частина",
               note='"військової частини А0000" - заголовок Відомості РОП/ВОП; цифри - номер власної в/ч (книга ЦВС, переведення).'),
    sb.Setting("SPECIAL_TASK_GROUP", label="Спеціальна група (як у рапортах)",
               note='Напр. "РТГР «Назва»" ("з ..." - повернення, "у/до ..." - ВД).'),
    sb.Setting("BCHS_SIGNAL_GROUP_NAME", label="Група Signal з файлами БЧС",
               note="Звідси завантажуються файли БЧС у resources/information_unit."),
    sb.Setting("REPORTS_SIGNAL_GROUP_NAME", required=False, label="Група Signal з рапортами",
               note="Щоденні рапорти й відомості ВОП-РОП. Порожньо - звіряння з Signal вимкнене."),
    sb.Setting("INFORMATION_UNIT_KEEP_FILE_NAME", label="Файл БЧС, який не видаляти",
               note="Файл resources/information_unit, який лишається перед завантаженням нових файлів БЧС (підрозділів, яких немає в групі Signal)."),
    sb.Setting("BRIGADE_MILITARY_UNITS", sb.LIST, required=False, label="Військові частини бригади",
               note="Номери через кому, напр. А0000, А0001. Переведення до такої частини (чи до власної) - ПРВДБ, до будь-якої іншої - ПРВДВЧ."),
)
# Параметри таблиці "Загальні", яких більше немає ({параметр: назва в книзі}):
# у книзі, записаній раніше, рядок ще є - не читається, а при запуску
# прибирається (_update_in_place).
OBSOLETE_SETTINGS = {"CONST_PAYMENT_CATEGORY_100_MAX_DAYS": "Ліміт днів категорії 100"}
# Те саме для таблиці "Групи статусів": жовтого виділення ПІБ "не весь місяць
# на службі" більше немає (рішення користувача 08.12.2026).
OBSOLETE_GROUPS = {"NOT_ON_DUTY_HIGHLIGHT_IGNORED_STATUSES": "Виділення ПІБ: не враховувати"}

MINIMUM_ON_30_HEADER = "Мінімум на 30"
SUBDIVISION_COLUMNS = (
    sb.Column("name", "Підрозділ", nonempty=True, width=28,
              note="Підрозділ так, як його пишуть у колонці ПІДРОЗДІЛ (напр. \"Підрозділ 1\"). Від кожного щодня очікується файл БЧС, у цьому порядку."),
    # Колонки може не бути (книга, записана до правила мінімуму на 30) -
    # тоді мінімумів немає.
    sb.Column("min_30", MINIMUM_ON_30_HEADER, sb.INT, required=False, width=16,
              note="Скільки людей підрозділу щонайменше мають бути на 30 (ОБЛІК для виплат) з 1-го числа місяця до "
                   "дати, обраної на старті: хоч один день 30 і жодного 100, 70 чи 170. Менше - жовте попередження в "
                   "терміналі. Порожньо - підрозділ не перевіряється."),
)

ON_30_EXCLUDED_COLUMNS = (
    sb.Column("name", "ПІБ", nonempty=True, width=40,
              note="Людина, якої правило мінімуму на 30 не стосується: у підрозділі вона не рахується, і її ПІБ в ОБЛІК "
                   "для виплат не заливається кольором 30."),
)
# Колонки колишньої таблиці "Ліміт категорії 100" (лише щоб їх прибрати).
LEGACY_ON_30_EXCLUDED_COLUMNS = ON_30_EXCLUDED_COLUMNS + (
    sb.Column("days", "Днів", sb.INT, required=False), sb.Column("color", "Колір", sb.BOOL, required=False),
)

_REVIEW_GROUP = "Не писати у файл ручної перевірки"
# Таблиці аркуша "Люди" мають спільні колонки аркуша, тож скрізь "ПІБ" -
# першою колонкою (однакова ширина), а вужчі - праворуч.
REVIEW_COLUMNS = (
    sb.Column("name", "ПІБ", nonempty=True, width=40),
    sb.Column("date", "Дата", sb.DATE, nonempty=True, width=13,
              note="Дата з квадратних дужок [дд.мм.рррр] у рядку файлу ручної перевірки."),
    sb.Column("review", "ОБЛІК (стройовий)", sb.BOOL, default=True, width=19, group=_REVIEW_GROUP,
              note="Так (чи порожньо) - не писати цей рядок у Потребує_ручної_перевірки.txt."),
    sb.Column("payments", "ОБЛІК для виплат", sb.BOOL, default=True, width=19, group=_REVIEW_GROUP,
              note="Так (чи порожньо) - не писати цей рядок у Потребує_ручної_перевірки_виплати.txt."),
)

ABSENT_COLUMNS = (
    sb.Column("name", "ПІБ", nonempty=True, width=40,
              note="Людина, якої підрозділи можуть не подавати у файлах БЧС (напр. довготривале лікування): для неї немає запису \"Немає в жодному файлі information_unit\"."),
)

# Ключ IGNORE_LISTS (constants.IGNORE_LIST_KEYS) -> назва звірки в аркуші:
# книги addons (та сама назва, що й у звіті mis_match.xlsx -
# constants.ADDON_BOOK_KINDS), далі - аркуші звірки підрозділів
# (content/mismatch_workbook.py: UNIT_REPORTS_SHEET_TITLE, UNIT_SCHEDULES_SHEET_TITLE) і
# аркуш перевірки ОБЛІК для виплат (PAYMENT_RULES_SHEET_TITLE).
ADDON_BOOKS = (
    ("BOOK_61", "book61"),
    ("CVS", "ЦВС"),
    ("COMBAT_TRAINING_JOURNAL", "журнал обліку БП"),
    ("TREATMENT_JOURNAL", "журнал лікування"),
    ("PPP", sr.PPP_BOOK_LABEL),
)
UNIT_CHECKS = (
    ("UNIT_REPORTS", "Рапорти підрозділів"),
    ("UNIT_SCHEDULES", "Відомості підрозділів"),
    ("PAYMENT_RULES", "Виплати - посада і ВЛК"),
)
BOOKS = ADDON_BOOKS + UNIT_CHECKS

IGNORE_COLUMNS = (
    sb.Column("name", "ПІБ", nonempty=True, width=40),
    sb.Column("book", "Звірка", nonempty=True, width=22, choices=tuple(label for _key, label in BOOKS),
              aliases=("Книга",),
              note="Де не показувати людину: аркуш книги resources/addons (книга впізнається за вмістом, назва "
                   "файлу не важить) - " + ", ".join(label for _key, label in ADDON_BOOKS) + "; або аркуш "
                   + " чи ".join(f"«{label}»" for _key, label in UNIT_CHECKS) + "."),
    sb.Column("start", "Початок", sb.DATE, nonempty=True, width=13),
    sb.Column("end", "Кінець", sb.DATE, width=13,
              note="Порожньо - лише день Початку. Обидві дати включно. «Рапорти підрозділів» і «Відомості "
                   "підрозділів» - дата, обрана для звірки (для рапортів - ще й інша дата тієї самої зміни), "
                   "«Виплати - посада і ВЛК» - дні ОБЛІК для виплат."),
)

# Статуси, їхні кольори й виплати (колишні STATUS_MEANINGS, STATUS_COLORS,
# PAYMENT_STATUS_* у constants.py) - три аркуші; стандартні значення -
# utils/default_statuses.py.
STATUSES_SHEET = "Статуси"
OVERRIDES_SHEET = "Заміни для виплат"
PRIORITY_SHEET = "Пріоритет статусів"
# Ключ словника налаштувань -> аркуш статусів (і правил статусів -
# utils/status_rules.py); значення None - аркуша в книзі немає.
STATUS_SHEETS = {
    "STATUSES": STATUSES_SHEET,
    "PAYMENT_STATUS_OVERRIDES": OVERRIDES_SHEET,
    "PAYMENT_STATUS_PRIORITY": PRIORITY_SHEET,
    **sr.RULE_SHEETS,
}
STATUS_KEYS = tuple(STATUS_SHEETS)

_PAYMENTS_GROUP = "ОБЛІК для виплат"
STATUS_COLUMNS = (
    sb.Column("status", "Статус", sb.NUMBER_TEXT, nonempty=True, width=18, group="ОБЛІК.xlsx",
              note="Назва статусу так, як її пише ОБЛІК.xlsx (напр. ВП, ШП), чи категорія виплати (10, 100, 100_БПШП). "
                   "Щоб перейменувати статус, змініть назву тут - більше ніде: решта аркушів і ОБЛІК.xlsx підхоплять "
                   "нову назву самі (розуміють і нову назву, і код). Категорії-числа не перейменовуються."),
    sb.Column("meaning", "Що означає", width=62, wrap=True, group="ОБЛІК.xlsx", note="Лише довідка - програма це не читає."),
    sb.Column("color", "Колір", sb.COLOR, width=10, required=False, group="ОБЛІК.xlsx",
              note="Залийте клітинку потрібним кольором (Головна -> Колір заливки) - так буде залито клітинку з цим "
                   "статусом в ОБЛІК.xlsx. Без заливки - клітинка лишається білою."),
    sb.Column("payment", "Записати завжди", sb.NUMBER_TEXT, width=16, group=_PAYMENTS_GROUP,
              note="Що записується в ОБЛІК для виплат замість цього статусу, хоч би що подав підрозділ: категорія "
                   "числом (10, 30, 100 ...) чи текстом (10_МЕД, 100_БПШП). Винятки: рядок таблиці "
                   f'"{OVERRIDES_SHEET}" для цього статусу й того, що подає підрозділ (напр. ЛМР | БПШП | '
                   f'100_БПШП), і пара в таблиці "{PRIORITY_SHEET}", де переміг статус підрозділу. Порожньо - '
                   f'статус лишається (або замінюється за таблицею "{OVERRIDES_SHEET}").'),
    sb.Column("fallback", "Якщо підрозділ не уточнив", sb.NUMBER_TEXT, width=17, group=_PAYMENTS_GROUP,
              note=f'Що записується, якщо аркуш "{OVERRIDES_SHEET}" цей статус не замінив (напр. НОВ -> 10). '
                   "Порожньо - статус лишається."),
    sb.Column("code", "Код", sb.NUMBER_TEXT, required=False, width=14,
              note="Незмінна технічна назва статусу - за нею програма впізнає його у своїх правилах (розпізнавання "
                   "рапортів, звірка з книгами addons і файлами БЧС). Не змінюйте; для нового статусу - порожньо."),
)

OVERRIDE_COLUMNS = (
    sb.Column("status", "Статус в ОБЛІК", sb.NUMBER_TEXT, nonempty=True, width=18,
              note="Статус клітинки ОБЛІК для виплат. РВЗ - ще не визначено (так само - порожня клітинка)."),
    sb.Column("unit_status", "Подає підрозділ", sb.NUMBER_TEXT, nonempty=True, width=18,
              note="Що на цю дату одностайно подають файли БЧС підрозділу (resources/information_unit)."),
    sb.Column("value", "Записати", sb.NUMBER_TEXT, nonempty=True, width=18,
              note="Що записати в клітинку ОБЛІК для виплат: категорію (10, 100, 10_МЕД ...) чи статус."),
)

PRIORITY_COLUMNS = (
    sb.Column("first", "Статус", sb.NUMBER_TEXT, nonempty=True, width=18),
    sb.Column("second", "Інший статус", sb.NUMBER_TEXT, nonempty=True, width=18),
    sb.Column("winner", "Перемагає", sb.NUMBER_TEXT, nonempty=True, width=18,
              note="Один з двох статусів рядка. Переміг статус з файлу підрозділу - ОБЛІК для виплат пише його, а не "
                   "статус ОБЛІК (лише коли всі файли підрозділу на цю дату подають саме його)."),
)

# Де в книзі живе кожен колишній ключ data.json - для повідомлень про помилку
# (constants.py перевіряє значення вже після читання книги).
# Аркуші книги: на кожному - кілька таблиць зі смугою "■ назва"
# (settings_book.write_sections, locate_table). Назви таблиць - колишні назви
# аркушів (*_SHEET вище), тож книга, де кожна таблиця мала власний аркуш,
# читається так само.
PEOPLE_BOOK_SHEET = "Люди"
STATUSES_BOOK_SHEET = sr.STATUSES_BOOK_SHEET
PAYMENTS_BOOK_SHEET = "Виплати"
GENERAL_BOOK_SHEET = "Загальні"

# Таблиця -> аркуш, на якому вона лежить.
PLACE = {
    ON_30_EXCLUDED_SHEET: PEOPLE_BOOK_SHEET,
    ABSENT_SHEET: PEOPLE_BOOK_SHEET,
    IGNORE_SHEET: PEOPLE_BOOK_SHEET,
    REVIEW_SHEET: PEOPLE_BOOK_SHEET,
    STATUSES_SHEET: STATUSES_BOOK_SHEET,
    OVERRIDES_SHEET: PAYMENTS_BOOK_SHEET,
    PRIORITY_SHEET: PAYMENTS_BOOK_SHEET,
    GENERAL_SHEET: GENERAL_BOOK_SHEET,
    SUBDIVISIONS_SHEET: GENERAL_BOOK_SHEET,
    **sr.PLACE,
}


def _label(table):
    """'Люди", таблиця "Не подаються в БЧС' - для sb.location."""
    return sb.table_label(PLACE[table], table)


SOURCES = {
    "EXCLUDE_NAMES": f'аркуш "{_label(ON_30_EXCLUDED_SHEET)}"',
    "SUBDIVISION_MINIMUM_ON_30": f'аркуш "{_label(SUBDIVISIONS_SHEET)}", колонка "{MINIMUM_ON_30_HEADER}"',
    "EXCLUDE_FROM_REVIEW": f'аркуш "{_label(REVIEW_SHEET)}", колонка "{REVIEW_COLUMNS[2].header}"',
    "EXCLUDE_FROM_PAYMENTS_REVIEW": f'аркуш "{_label(REVIEW_SHEET)}", колонка "{REVIEW_COLUMNS[3].header}"',
    "EXCLUDE_ABSENT_FROM_INFORMATION_UNIT": f'аркуш "{_label(ABSENT_SHEET)}"',
    "IGNORE_LISTS": f'аркуш "{_label(IGNORE_SHEET)}"',
}


def source_of(key):
    """'НАЛАШТУВАННЯ.xlsx, аркуш "..." (KEY)' - місце значення key для повідомлень."""
    place = SOURCES.get(key)
    return f"{sb.SETTINGS_FILE_NAME}, {place} ({key})" if place else f"{sb.SETTINGS_FILE_NAME} ({key})"


# Підказка під смугою кожної таблиці.
TABLE_HINTS = {
    REVIEW_SHEET: "Уже перевірені пари «дата + ПІБ»: їх не треба писати у файли output/Потребує_ручної_перевірки*.txt. "
                  "«Так» у колонці - не писати в цей файл (порожньо - теж «Так»). Нова пара - новий рядок.",
    IGNORE_SHEET: "Люди й дні, яких не показувати в output/mis_match.xlsx: на аркуші книги resources/addons, "
                  "«Рапорти підрозділів» чи «Відомості підрозділів» (обрана дата звірки) або "
                  "«Виплати - посада і ВЛК» (дні ОБЛІК для виплат). "
                  "«Кінець» порожньо - лише день «Початку»; обидві дати включно. Рапорти й відомості звіряються лише "
                  "за обрану дату, тож їхні рядки з минулими датами можна видаляти.",
    ON_30_EXCLUDED_SHEET: "Люди, яких правило «мінімум людей підрозділу на 30» не стосується: у підрозділі "
                          "вони не рахуються, і їхні ПІБ в ОБЛІК для виплат не заливаються кольором 30.",
    ABSENT_SHEET: "Люди, яких підрозділи можуть не подавати у файлах БЧС (напр. довготривале лікування): для них немає "
                  "запису «Немає в жодному файлі information_unit».",
    STATUSES_SHEET: "«Колір» - сама заливка клітинки: оберіть її в Excel (Головна -> Колір заливки), і тим самим кольором "
                    "буде залито клітинку з цим статусом в ОБЛІК.xlsx. Праворуч - що пише ОБЛІК для виплат замість "
                    "статусу. Перейменувати статус - лише тут: змініть «Статус», і нову назву самі підхоплять решта "
                    "таблиць і ОБЛІК.xlsx (сірий «Код» не чіпайте - за ним статус знають правила). Новий статус - "
                    "новий рядок з порожнім «Код».",
    OVERRIDES_SHEET: "Якщо в ОБЛІК для виплат у клітинці «Статус в ОБЛІК», а файли БЧС підрозділу на цю дату одностайно "
                     "подають «Подає підрозділ», у клітинку пишеться «Записати». Рядки РВЗ (ще не визначено) - головні: "
                     "так з файлів підрозділу береться категорія виплати." + sr.CODES_HINT,
    PRIORITY_SHEET: "Коли на одну дату для людини трапились обидва статуси рядка (різні файли підрозділу чи ОБЛІК і "
                    "файл підрозділу), правильним вважається «Перемагає». Якщо переміг статус з файлу підрозділу, "
                    "ОБЛІК для виплат пише його (з його «Записати завжди»): напр. рядок «ЛМР | БПШП | БПШП» - в ОБЛІК "
                    "ЛМР, рота подає БПШП, у ОБЛІК для виплат - 100_БПШП." + sr.CODES_HINT,
    GENERAL_SHEET: "Редагуйте жовті клітинки «Значення». Колонку «Параметр» не змінюйте: за нею програма знаходить рядок.",
    SUBDIVISIONS_SHEET: "Підрозділи, від яких щодня очікується файл БЧС: як у колонці ПІДРОЗДІЛ (напр. «Підрозділ 1»), у цьому "
                        "порядку. Новий підрозділ - новий рядок. «Мінімум на 30» - скільки людей підрозділу мають бути "
                        "на 30 з 1-го числа до обраної на старті дати (порожньо - не перевіряється).",
    **{name: hint for name, (_title, hint) in sr.SHEET_TITLES.items()},
}

_ROWS_HINT = (
    "Новий запис - у порожній рядок під таблицею; бракує рядків - вставте рядок усередині таблиці (правою кнопкою на "
    "номері рядка -> «Вставити»). Назви таблиць у смугах «■» і заголовки колонок не змінюйте."
)
# (аркуш, назва над таблицями, підказка, колір ярлика, таблиці згори донизу).
BOOK_SHEETS = (
    (PEOPLE_BOOK_SHEET, "Люди - винятки для окремих людей",
     "Чотири списки людей, для яких програма робить виняток. " + _ROWS_HINT, sb.TAB_MONTHLY,
     (REVIEW_SHEET, IGNORE_SHEET, ON_30_EXCLUDED_SHEET, ABSENT_SHEET)),
    (STATUSES_BOOK_SHEET, "Статуси - назви, кольори, виплати й особливі статуси",
     "Перша таблиця - усі статуси (перейменовують статус лише тут), друга - які статуси програма вважає статусом за "
     "замовчуванням, ВЛК, відпусткою тощо. " + _ROWS_HINT, sb.TAB_REPORT,
     (STATUSES_SHEET, sr.GROUPS_SHEET)),
    (PAYMENTS_BOOK_SHEET, "Виплати - що писати в ОБЛІК для виплат",
     "Заміни статусу, коли файли БЧС підрозділу його уточнюють, і пріоритет двох статусів на одну дату. " + _ROWS_HINT,
     sb.TAB_REPORT, (OVERRIDES_SHEET, PRIORITY_SHEET)),
    (sr.REPORTS_BOOK_SHEET, "Рапорти - як програма розпізнає щоденні рапорти",
     "Заголовки таблиць і речення рапорту, з яких програма бере статус, і що робити, коли рапорти на одну дату дали два "
     "різні статуси. Змінюйте обережно. " + _ROWS_HINT, sb.TAB_TEXTS,
     (sr.HEADINGS_SHEET, sr.SENTENCES_SHEET, sr.REPORT_CONFLICTS_SHEET)),
    (sr.ADDONS_BOOK_SHEET, "Звірка з addons - статуси Табеля й записи книг",
     "Як Табель звіряється з книгами resources/addons (book61, ЦВС, журнали). Змінюйте обережно. " + _ROWS_HINT,
     sb.TAB_TEXTS, (sr.ADDONS_SHEET, sr.EQUIVALENT_SHEET, sr.TRAINING_SHEET)),
    (GENERAL_BOOK_SHEET, "Загальні - назви підрозділу, групи Signal, підрозділи",
     "Налаштовується один раз. " + _ROWS_HINT, sb.TAB_GENERAL, (GENERAL_SHEET, SUBDIVISIONS_SHEET)),
)
# [(аркуш, таблиця), ...] - усі таблиці теперішнього вигляду книги.
BOOK_TABLES = tuple((sheet_name, table) for sheet_name, _title, _hint, _color, tables in BOOK_SHEETS for table in tables)
# [(аркуш, колишня назва таблиці), ...] (TABLE_ALIASES) - така смуга теж знайома
# програмі, а не невідома таблиця (sb.unknown_bands).
LEGACY_TABLES = tuple((PLACE[table], alias) for table, aliases in TABLE_ALIASES.items() for alias in aliases)


def missing_book_tables(settings_path):
    """sb.missing_tables для BOOK_TABLES, але таблиця під колишньою назвою
    (TABLE_ALIASES) є: книга, записана до перейменування, через це не
    переписується."""
    return [
        (sheet_name, table) for sheet_name, table in sb.missing_tables(settings_path, BOOK_TABLES)
        if all(sb.missing_tables(settings_path, [(sheet_name, alias)]) for alias in TABLE_ALIASES.get(table, ()))
    ]

INSTRUCTIONS_TITLE = "НАЛАШТУВАННЯ табеля"
INSTRUCTIONS_INTRO = (
    "Усе, що налаштовується під ваш підрозділ, - у цій книзі: кілька аркушів, на кожному - кілька таблиць зі смугою "
    "«■ назва». Назви таблиць і заголовки колонок не змінюйте; пояснення колонки - у примітці до її заголовка (червоний "
    "кутик). Помилку в книзі програма покаже при запуску: аркуш, таблицю, рядок і колонку."
)


def _at(table):
    return PLACE[table], table


INSTRUCTIONS_TASKS = (
    ("Людину вже перевірено вручну - не писати її в Потребує_ручної_перевірки*.txt", (_at(REVIEW_SHEET),)),
    ("Не показувати людину в mis_match.xlsx за певні дні (книги resources/addons, рапорти й відомості підрозділів)",
     (_at(IGNORE_SHEET),)),
    ("Правило мінімуму людей на 30 не стосується людини", (_at(ON_30_EXCLUDED_SHEET),)),
    ("Людину підрозділ може не подавати у файлах БЧС", (_at(ABSENT_SHEET),)),
    ("Перейменувати статус, змінити його колір чи виплату, додати новий статус", (_at(STATUSES_SHEET),)),
    ("Що програма вважає відпусткою, статусом за замовчуванням, переведенням тощо", (_at(sr.GROUPS_SHEET),)),
    ("Що писати в ОБЛІК для виплат, коли підрозділ уточнює статус", (_at(OVERRIDES_SHEET), _at(PRIORITY_SHEET))),
    ("Програма не розпізнає новий заголовок чи речення рапорту", (_at(sr.HEADINGS_SHEET), _at(sr.SENTENCES_SHEET))),
    ("Правила звірки статусів з книгами addons", (_at(sr.ADDONS_SHEET), _at(sr.EQUIVALENT_SHEET), _at(sr.TRAINING_SHEET))),
    ("Назва підрозділу, групи Signal", (_at(GENERAL_SHEET),)),
    ("Новий підрозділ, від якого щодня має бути файл БЧС; мінімум його людей на 30", (_at(SUBDIVISIONS_SHEET),)),
)
INSTRUCTIONS_TIPS = (
    "Дати - дд.мм.рррр або звичайна дата Excel. «Так»/«Ні» - зі списку в клітинці (зелене - Так, сіре - Ні). Кілька "
    "значень в одній клітинці - через кому.",
    "Новий запис - у порожній рядок під таблицею; бракує - вставте рядок усередині таблиці (правою кнопкою на номері "
    "рядка -> «Вставити»). Порожні рядки програма пропускає. Власні колонки праворуч таблиці - можна, програма їх не читає.",
)


def _text_rows(rows, key):
    return [row[key] for _row_number, row in rows]


def _book_key(label, row_number):
    wanted = sb.normalize_name(label)
    for key, book_label in BOOKS:
        if wanted in (sb.normalize_name(key), sb.normalize_name(book_label)):
            return key
    labels = ", ".join(book_label for _key, book_label in BOOKS)
    raise sb.SettingsError(f"{sb.location(_label(IGNORE_SHEET), row_number, IGNORE_COLUMNS[1].header)}: "
                           f"невідома звірка {label!r} - можна: {labels}.")


def _present_section(workbook, table):
    """Назва, під якою таблиця table є в книзі: теперішня чи колишня
    (TABLE_ALIASES). Немає жодної - теперішня."""
    for name in (table, *TABLE_ALIASES.get(table, ())):
        if sb.has_table(workbook, PLACE[table], name):
            return name
    return table


status_value = sr.status_value
# Статус для порівняння (той самий, що й у content/oblik_timesheet.py: без
# урахування регістру й зайвих пробілів).
_status_norm = sr.status_norm


def _check_unique_statuses(rows, keys, sheet_name, header):
    seen = {}
    for row_number, row in rows:
        key = tuple(_status_norm(status_value(row[name])) for name in keys)
        if key in seen:
            raise sb.SettingsError(f"{sb.location(sheet_name, row_number, header)}: такий рядок уже є в рядку {seen[key]}.")
        seen[key] = row_number


def _check_status_names(rows):
    """Назва статусу (колонка "Статус") не може збігатися з кодом іншого
    статусу (тоді незрозуміло, про який мова), а категорія-число не
    перейменовується (так її пише ОБЛІК для виплат)."""
    codes = {_status_norm(row["code"] or row["status"]): row_number for row_number, row in rows}
    for row_number, row in rows:
        code = row["code"] or row["status"]
        if _status_norm(row["status"]) == _status_norm(code):
            continue  # не перейменовано (повтори ловить _check_unique_statuses)
        if str(code).isdigit():
            raise sb.SettingsError(
                f'{sb.location(_label(STATUSES_SHEET), row_number, "Статус")}: категорію виплати {code} не перейменовують - '
                f'поверніть "{code}".'
            )
        other = codes.get(_status_norm(row["status"]))
        if other is not None and other != row_number:
            raise sb.SettingsError(
                f'{sb.location(_label(STATUSES_SHEET), row_number, "Статус")}: назва "{row["status"]}" - це код статусу з рядка '
                f"{other}; оберіть іншу назву."
            )


def read_statuses(workbook):
    """Три аркуші статусів -> {"STATUSES": [...], "PAYMENT_STATUS_OVERRIDES":
    [...], "PAYMENT_STATUS_PRIORITY": [...]}; аркуша, якого в книзі немає, -
    None (книга, створена до появи цих аркушів). Статус без коду (новий рядок
    користувача) - код дорівнює назві."""
    result = dict.fromkeys(STATUS_KEYS)
    if sb.has_table(workbook, *_at(STATUSES_SHEET)):
        rows = sb.read_rows(workbook, PLACE[STATUSES_SHEET], STATUS_COLUMNS, section=STATUSES_SHEET)
        _check_status_names(rows)
        _check_unique_statuses(rows, ("status",), _label(STATUSES_SHEET), "Статус")
        coded = [(row_number, {**row, "code": row["code"] or row["status"]}) for row_number, row in rows]
        _check_unique_statuses(coded, ("code",), _label(STATUSES_SHEET), "Код")
        result["STATUSES"] = [
            {"status": row["status"], "code": row["code"], "meaning": row["meaning"], "color": row["color"],
             "payment": status_value(row["payment"]), "fallback": status_value(row["fallback"])}
            for _row_number, row in coded
        ]
    if sb.has_table(workbook, *_at(OVERRIDES_SHEET)):
        rows = sb.read_rows(workbook, PLACE[OVERRIDES_SHEET], OVERRIDE_COLUMNS, section=OVERRIDES_SHEET)
        _check_unique_statuses(rows, ("status", "unit_status"), _label(OVERRIDES_SHEET), "Подає підрозділ")
        result["PAYMENT_STATUS_OVERRIDES"] = [
            {"status": row["status"], "unit_status": status_value(row["unit_status"]), "value": status_value(row["value"])}
            for _row_number, row in rows
        ]
    if sb.has_table(workbook, *_at(PRIORITY_SHEET)):
        rows = sb.read_rows(workbook, PLACE[PRIORITY_SHEET], PRIORITY_COLUMNS, section=PRIORITY_SHEET)
        priority = []
        for row_number, row in rows:
            first, second, winner = (status_value(row[key]) for key in ("first", "second", "winner"))
            if _status_norm(winner) not in (_status_norm(first), _status_norm(second)):
                raise sb.SettingsError(
                    f'{sb.location(_label(PRIORITY_SHEET), row_number, "Перемагає")}: має бути один з двох статусів рядка ({first} чи {second}).'
                )
            priority.append({"first": first, "second": second, "winner": winner})
        result["PAYMENT_STATUS_PRIORITY"] = priority
    result.update(sr.read_rules(workbook))
    groups = result.get("STATUS_GROUPS")
    if groups is not None:
        # Групи, яких у книзі ще немає (sr.GROUPS_ADDED_LATER), - стандартні;
        # рядок у книгу дописує _add_missing_status_groups.
        defaults = default_statuses.default_rule_data()["STATUS_GROUPS"]
        result["STATUS_GROUPS"] = {**groups, **{key: defaults[key] for key in sr.GROUPS_ADDED_LATER if key not in groups}}
    return _with_status_rows_added_later(_with_override_rows_added_later(_with_status_payments_added_later(
        _with_heading_rows_added_later(_with_conflict_rows_added_later(_with_addon_rows_added_later(
            _without_legacy_combined_category(_with_current_meanings(result))))))))


# Рядки таблиці "Звірка з addons", що з'явились, коли книги вже були в роботі
# (статус, тип книги, аркуш, завжди). У книзі, де для статусу ще немає рядка з
# таким "Завжди", рядок читається як стандартний
# (_with_addon_rows_added_later) і дописується під таблицею
# (_add_missing_addon_rows). "полон" - рішення користувача 01.12.2026: у
# Табелі полон - людина має бути на аркуші "В полоні" книги ЦВС
# (default_statuses.ADDON_REQUIRED_SHEETS), а рядок book61 - як був.
ADDON_ROWS_ADDED_LATER = (("полон", "cvs", "В полоні", True),)


def _missing_addon_rows(present):
    """Рядки ADDON_ROWS_ADDED_LATER, яких немає серед present - {(статус для
    порівняння, завжди)} рядків книги."""
    return [row for row in ADDON_ROWS_ADDED_LATER if (_status_norm(row[0]), row[3]) not in present]


def _with_addon_rows_added_later(statuses):
    rows = statuses.get("ADDON_STATUSES")
    if rows is None:
        return statuses
    missing = _missing_addon_rows({(_status_norm(row["status"]), row["required"]) for row in rows})
    added = [{"status": status, "book": book, "sheet": sheet, "required": required, "table_priority": [], "nested": []}
             for status, book, sheet, required in missing]
    return {**statuses, "ADDON_STATUSES": [*rows, *added]} if added else statuses


# Рядки таблиці "Конфлікт у рапортах", що з'явились, коли книги вже були в
# роботі (статус, інший статус, перемагає - як їх пише
# default_statuses.default_rule_data). Як і ADDON_ROWS_ADDED_LATER: у книзі, де
# для цієї пари рядка ще немає (з будь-яким "Перемагає" - вибір користувача
# лишається), рядок читається як стандартний (_with_conflict_rows_added_later)
# і дописується під записами таблиці (_add_missing_conflict_rows). {ППД, СЗЧ}
# -> СЗЧ - рішення користувача 14.12.2026 (default_statuses.STATUS_CONFLICT_OVERRIDES).
CONFLICT_ROWS_ADDED_LATER = (("СЗЧ", "ППД", "СЗЧ"),)


def _conflict_pair(first, second):
    return frozenset((_status_norm(status_value(first)), _status_norm(status_value(second))))


def _missing_conflict_rows(present):
    """Рядки CONFLICT_ROWS_ADDED_LATER, пари яких немає серед present - {пара
    статусів для порівняння (_conflict_pair)} рядків книги."""
    return [row for row in CONFLICT_ROWS_ADDED_LATER if _conflict_pair(*row[:2]) not in present]


# Рядки таблиці "Заголовки рапорту", що з'явились, коли книги вже були в
# роботі (слова в заголовку, статус). Як і CONFLICT_ROWS_ADDED_LATER: у книзі,
# де жоден рядок ще не містить цих слів (і вони - жодного з її слів: свій
# рядок користувача лишається), рядок читається як стандартний
# (_with_heading_rows_added_later) і дописується під записами таблиці
# (_add_missing_heading_rows). "безвіст" -> БЗ - рішення користувача
# 20.12.2026 (заголовок "Безвісти зниклі:", default_statuses.STATUS_HEADING_RULES).
HEADING_ROWS_ADDED_LATER = (("безвіст", "БЗ"),)


def _missing_heading_rows(present):
    """Рядки HEADING_ROWS_ADDED_LATER, чиїх слів немає серед present - слів
    у заголовку (нижній регістр) рядків книги."""
    return [row for row in HEADING_ROWS_ADDED_LATER
            if not any(row[0] in keyword or keyword in row[0] for keyword in present if keyword)]


def _with_heading_rows_added_later(statuses):
    rows = statuses.get("HEADING_RULES")
    if rows is None:
        return statuses
    missing = _missing_heading_rows({" ".join(str(row["keyword"]).lower().split()) for row in rows})
    added = [{"keyword": keyword, "status": status} for keyword, status in missing]
    return {**statuses, "HEADING_RULES": [*rows, *added]} if added else statuses


def _with_conflict_rows_added_later(statuses):
    rows = statuses.get("REPORT_CONFLICTS")
    if rows is None:
        return statuses
    missing = _missing_conflict_rows({_conflict_pair(row["first"], row["second"]) for row in rows})
    added = [{"first": first, "second": second, "winner": winner} for first, second, winner in missing]
    return {**statuses, "REPORT_CONFLICTS": [*rows, *added]} if added else statuses


# Значення "Записати завжди" таблиці "Статуси", що з'явились, коли книги вже
# були в роботі (код статусу, значення). У книзі, де в рядку статусу ця
# клітинка ще порожня, значення читається як стандартне
# (_with_status_payments_added_later) і записується в клітинку
# (_add_missing_status_payments); інше значення користувача лишається. ДТЛ ->
# 10_МЕД - рішення користувача 22.12.2026 (default_statuses.PAYMENT_STATUS_CONVERSIONS).
STATUS_PAYMENTS_ADDED_LATER = (("ДТЛ", "10_МЕД"),)

# Рядки таблиці "Заміни для виплат", що з'явились, коли книги вже були в
# роботі (статус в ОБЛІК, подає підрозділ, записати). Як і
# CONFLICT_ROWS_ADDED_LATER: у книзі, де рядка з цією парою статусів ще немає
# (з будь-яким "Записати" - вибір користувача лишається), рядок читається як
# стандартний (_with_override_rows_added_later) і дописується під записами
# таблиці (_add_missing_override_rows). ДТЛ після бойового поранення - рішення
# користувача 22.12.2026 (default_statuses.PAYMENT_STATUS_OVERRIDES["ДТЛ"]).
OVERRIDE_ROWS_ADDED_LATER = (("ДТЛ", "БПШП", "100_ДТЛ"), ("ДТЛ", "ВПБП", "100_ВПБП"))


# Рядки таблиці "Статуси", що з'явились, коли книги вже були в роботі (коди
# стандартних статусів default_statuses). У книзі, де статусу з таким кодом чи
# назвою ще немає, рядок читається як стандартний
# (_with_status_rows_added_later) і дописується під записами таблиці разом з
# кольором (_add_missing_status_rows). НеВип - рішення користувача 23.12.2026
# (default_statuses.PAYMENT_NOT_PAID_STATUS).
STATUS_ROWS_ADDED_LATER = (default_statuses.PAYMENT_NOT_PAID_STATUS,)


# Довідкові тексти, які програма писала в книгу раніше, а правило відтоді
# змінилось: "Що означає" статусів ({код: колишні тексти}) і пояснення "Групи
# статусів" ({ключ: колишні тексти}). У книзі стають теперішніми
# (_refresh_outdated_texts), а "Що означає" вже й читається теперішнім
# (_with_current_meanings); текст, який користувач написав сам, лишається.
OUTDATED_MEANINGS = {
    default_statuses.PAYMENT_NOT_PAID_STATUS: (
        "Не виплачувати: лікування понад 4 місяці без свіжої ВЛК (пише ОБЛІК для виплат)",),
}
OUTDATED_GROUP_NOTES = {
    "PAYMENT_LONG_TREATMENT_STATUSES": (
        "ОБЛІК для виплат: виплата в день з таким статусом, коли лікування (за книгами addons) триває понад 4 місяці, "
        "а висновку ВЛК після цих 4 місяців, датованого цим чи минулим місяцем, немає, - у mis_match.xlsx, аркуш "
        "«Виплати - посада і ВЛК». Порожньо - не перевіряти.",),
}


def _current_meaning(code, meaning):
    """Теперішнє "Що означає" статусу code, якщо meaning - застаріле, інакше meaning."""
    if meaning in OUTDATED_MEANINGS.get(code, ()):
        return default_statuses.STATUS_MEANINGS[code]
    return meaning


def _with_current_meanings(statuses):
    if statuses.get("STATUSES") is None:
        return statuses
    return {**statuses, "STATUSES": [{**row, "meaning": _current_meaning(row["code"], row["meaning"])}
                                     for row in statuses["STATUSES"]]}


def _status_row_added_later(code):
    """Стандартний рядок таблиці "Статуси" для коду code."""
    return next(row for row in default_statuses.default_status_data()["STATUSES"] if row["code"] == code)


def _missing_status_rows(present):
    """Коди STATUS_ROWS_ADDED_LATER, яких немає серед present - назв і кодів
    рядків книги (_status_norm)."""
    return [code for code in STATUS_ROWS_ADDED_LATER if _status_norm(code) not in present]


def _with_status_rows_added_later(statuses):
    rows = statuses.get("STATUSES")
    if rows is None:
        return statuses
    present = {_status_norm(str(row[key])) for row in rows for key in ("status", "code") if row.get(key) is not None}
    added = [_status_row_added_later(code) for code in _missing_status_rows(present)]
    return {**statuses, "STATUSES": [*rows, *added]} if added else statuses


def _status_payment_added_later(code):
    """Значення STATUS_PAYMENTS_ADDED_LATER для статусу з кодом code чи None."""
    return next((payment for status, payment in STATUS_PAYMENTS_ADDED_LATER
                 if code is not None and _status_norm(status) == _status_norm(str(code))), None)


def _with_status_payments_added_later(statuses):
    rows = statuses.get("STATUSES")
    if rows is None:
        return statuses
    updated = [{**row, "payment": status_value(added)}
               if row["payment"] is None and (added := _status_payment_added_later(row["code"])) else row
               for row in rows]
    return {**statuses, "STATUSES": updated} if updated != rows else statuses


def _override_pair(status, unit_status):
    return _status_norm(str(status_value(status))), _status_norm(str(status_value(unit_status)))


def _missing_override_rows(present):
    """Рядки OVERRIDE_ROWS_ADDED_LATER, пар яких немає серед present - {пара
    (_override_pair)} рядків книги."""
    return [row for row in OVERRIDE_ROWS_ADDED_LATER if _override_pair(*row[:2]) not in present]


def _with_override_rows_added_later(statuses):
    rows = statuses.get("PAYMENT_STATUS_OVERRIDES")
    if rows is None:
        return statuses
    missing = _missing_override_rows({_override_pair(row["status"], row["unit_status"]) for row in rows})
    added = [{"status": status, "unit_status": status_value(unit_status), "value": status_value(value)}
             for status, unit_status, value in missing]
    return {**statuses, "PAYMENT_STATUS_OVERRIDES": [*rows, *added]} if added else statuses


# Колишня спільна категорія виплати зниклих безвісти, полонених та
# інтернованих: її більше немає (рішення користувача) - табель пише "БЗ",
# "полон" та "Інт" окремо, а в одну категорію виплати їх об'єднує
# generator_br_and_report_for_money. У книзі, записаній раніше (таблиці
# "Статуси", "Заміни для виплат", "Пріоритет статусів", "Групи статусів"), вона
# ще трапляється - читається так, наче її немає (_without_legacy_combined_category).
LEGACY_COMBINED_CATEGORY = "100_БЗ"
LEGACY_COMBINED_STATUSES = ("БЗ", "полон", "Інт")


def _is_legacy_combined(value):
    return value is not None and _status_norm(value) == _status_norm(LEGACY_COMBINED_CATEGORY)


def _instead_of_legacy(values):
    """Статуси values, де LEGACY_COMBINED_CATEGORY стала трьома
    LEGACY_COMBINED_STATUSES (без повторів, у тому самому порядку)."""
    result = []
    for value in values:
        for status in (LEGACY_COMBINED_STATUSES if _is_legacy_combined(value) else (value,)):
            if all(_status_norm(status) != _status_norm(present) for present in result):
                result.append(status)
    return result


def _without_legacy_combined_category(statuses):
    """statuses (read_statuses) без LEGACY_COMBINED_CATEGORY: її рядок у
    "Статуси" і заміни на неї ("Записати завжди", "Якщо підрозділ не уточнив",
    "Заміни для виплат") прибираються, а в "Пріоритет статусів" і "Групи
    статусів" вона стає трьома статусами LEGACY_COMBINED_STATUSES. Реальний
    випадок: БЗ, полон та Інт в ОБЛІК для виплат ставали "100_БЗ"."""
    statuses = dict(statuses)
    if statuses.get("STATUSES") is not None:
        statuses["STATUSES"] = [
            {**row, **{key: None for key in ("payment", "fallback") if _is_legacy_combined(row.get(key))}}
            for row in statuses["STATUSES"] if not _is_legacy_combined(row["code"])
        ]
    if statuses.get("PAYMENT_STATUS_OVERRIDES") is not None:
        statuses["PAYMENT_STATUS_OVERRIDES"] = [
            row for row in statuses["PAYMENT_STATUS_OVERRIDES"]
            if not any(_is_legacy_combined(row[key]) for key in ("status", "unit_status", "value"))
        ]
    if statuses.get("PAYMENT_STATUS_PRIORITY") is not None:
        statuses["PAYMENT_STATUS_PRIORITY"] = [
            row for _index, row in _expand_legacy_priority(enumerate(statuses["PAYMENT_STATUS_PRIORITY"]))
        ]
    if statuses.get("STATUS_GROUPS") is not None:
        statuses["STATUS_GROUPS"] = {key: _instead_of_legacy(values) for key, values in statuses["STATUS_GROUPS"].items()}
    return statuses


def _expand_legacy_priority(rows):
    """rows - [(джерело, {"first", "second", "winner"}), ...] "Пріоритету
    статусів" -> такий самий список, де рядок з LEGACY_COMBINED_CATEGORY став
    рядком для кожного з LEGACY_COMBINED_STATUSES, а пара статусів, що вже
    траплялась вище, пропущена (діє перший рядок пари)."""
    result, pairs = [], []
    for source, row in rows:
        for status in (LEGACY_COMBINED_STATUSES if any(map(_is_legacy_combined, row.values())) else (None,)):
            expanded = {key: status if _is_legacy_combined(value) else value for key, value in row.items()}
            pair = {_status_norm(expanded["first"]), _status_norm(expanded["second"])}
            if pair not in pairs:
                pairs.append(pair)
                result.append((source, expanded))
    return result


def with_default_statuses(data):
    """data, де аркушів статусів бракує (None чи немає ключа), - зі стандартними
    статусами (utils/default_statuses.py)."""
    defaults = default_statuses.default_status_data()
    return {**data, **{key: defaults[key] for key in STATUS_KEYS if data.get(key) is None}}


def _code_mapper(statuses):
    """code_of(значення): назва чи код статусу (без урахування регістру й зайвих
    пробілів) -> код; невідоме значення - як є (число - числом)."""
    codes = {}
    for row in statuses:
        code = row.get("code") or row["status"]
        codes[_status_norm(str(code))] = code
        codes[_status_norm(str(row["status"]))] = code

    def code_of(value):
        return status_value(codes.get(_status_norm(value), value)) if isinstance(value, str) else value

    return code_of


def status_rules(data, special_group_name, transfer_heading_marker):
    """Аркуші правил статусів (utils/status_rules.py) -> значення constants.py
    (DEFAULT_STATUS, LEAVE_STATUSES, STATUS_HEADING_RULES, ADDON_* ...) - за
    кодами статусів."""
    data = with_default_statuses(data)
    return sr.build_rules(data, _code_mapper(data["STATUSES"]), special_group_name, transfer_heading_marker)


def status_tables(data):
    """Аркуші статусів -> словники, з якими працює код табеля (constants.py):
    STATUS_MEANINGS, STATUS_COLORS, PAYMENT_STATUS_CONVERSIONS,
    PAYMENT_STATUS_OVERRIDES, PAYMENT_STATUS_FALLBACKS, PAYMENT_STATUS_PRIORITY -
    за кодами статусів (так на них посилаються правила програми), і
    STATUS_NAMES - {код: назва} перейменованих статусів (content/status_names.py).
    Статус з цифр - числом (так він стоїть у клітинці ОБЛІК.xlsx). На аркушах
    замін і пріоритету, як і в колонках виплат, статус можна писати і назвою,
    і кодом."""
    data = with_default_statuses(data)
    statuses = data["STATUSES"]
    code_of = _code_mapper(statuses)

    overrides = {}
    for row in data["PAYMENT_STATUS_OVERRIDES"]:
        overrides.setdefault(code_of(row["status"]), {})[code_of(row["unit_status"])] = code_of(row["value"])
    by_code = [(status_value(row.get("code") or row["status"]), row) for row in statuses]
    return {
        "STATUS_MEANINGS": {str(code): row["meaning"] for code, row in by_code if row["meaning"]},
        "STATUS_COLORS": {code: row["color"] for code, row in by_code if row["color"]},
        "PAYMENT_STATUS_CONVERSIONS": {code: code_of(row["payment"]) for code, row in by_code if row["payment"] is not None},
        "PAYMENT_STATUS_OVERRIDES": overrides,
        "PAYMENT_STATUS_FALLBACKS": {code: code_of(row["fallback"]) for code, row in by_code if row["fallback"] is not None},
        "PAYMENT_STATUS_PRIORITY": {
            frozenset({code_of(row["first"]), code_of(row["second"])}): code_of(row["winner"])
            for row in data["PAYMENT_STATUS_PRIORITY"]
        },
        "STATUS_NAMES": {
            str(code): str(row["status"]) for code, row in by_code if str(row["status"]) != str(code)
        },
    }


def read_settings(path):
    """Книга -> словник форми колишнього resources/data.json (і статуси -
    STATUS_KEYS, read_statuses)."""
    with sb.open_for_reading(path) as workbook:
        general = sb.read_settings_sheet(workbook, PLACE[GENERAL_SHEET], GENERAL_SETTINGS, section=GENERAL_SHEET)
        subdivisions = [row for _row_number, row in
                        sb.read_rows(workbook, PLACE[SUBDIVISIONS_SHEET], SUBDIVISION_COLUMNS, section=SUBDIVISIONS_SHEET)]
        excluded, review, absent, ignore = (
            sb.read_rows(workbook, PLACE[table], columns, section=_present_section(workbook, table), optional_sheet=True)
            for table, columns in (
                (ON_30_EXCLUDED_SHEET, ON_30_EXCLUDED_COLUMNS), (REVIEW_SHEET, REVIEW_COLUMNS),
                (ABSENT_SHEET, ABSENT_COLUMNS), (IGNORE_SHEET, IGNORE_COLUMNS),
            )
        )
        statuses = read_statuses(workbook)

    groups = {"SPECIAL_TASK_GROUP": general["SPECIAL_TASK_GROUP"], "BCHS_SIGNAL_GROUP_NAME": general["BCHS_SIGNAL_GROUP_NAME"]}
    if general["REPORTS_SIGNAL_GROUP_NAME"]:
        groups["REPORTS_SIGNAL_GROUP_NAME"] = general["REPORTS_SIGNAL_GROUP_NAME"]

    ignore_lists = {key: [] for key, _label in BOOKS}
    for row_number, row in ignore:
        start, end = row["start"], row["end"]
        period = start if not end or end == start else f"{start}-{end}"
        ignore_lists[_book_key(row["book"], row_number)].append({"period": period, "name": row["name"]})

    data = {
        "unit": {key: general[key] for key in UNIT_KEYS},
        "groups": groups,
        "INFORMATION_UNIT_KEEP_FILE_NAME": general["INFORMATION_UNIT_KEEP_FILE_NAME"],
        "company_sections": {"SEQUENCE": [row["name"] for row in subdivisions]},
        "SUBDIVISION_MINIMUM_ON_30": {row["name"]: row["min_30"] for row in subdivisions if row["min_30"] is not None},
        "EXCLUDE_NAMES": _text_rows(excluded, "name"),
        "EXCLUDE_ABSENT_FROM_INFORMATION_UNIT": _text_rows(absent, "name"),
        "EXCLUDE_FROM_PAYMENTS_REVIEW": [
            {"date": row["date"], "name": row["name"]} for _row_number, row in review if row["payments"]
        ],
        "EXCLUDE_FROM_REVIEW": [
            {"date": row["date"], "name": row["name"]} for _row_number, row in review if row["review"]
        ],
        "IGNORE_LISTS": ignore_lists,
        **statuses,
    }
    if general["BRIGADE_MILITARY_UNITS"]:
        data["BRIGADE_MILITARY_UNITS"] = general["BRIGADE_MILITARY_UNITS"]
    return data


_PERIOD_RE = re.compile(r"\s*(\d{1,2}\.\d{1,2}\.\d{4})\s*(?:[-–—]\s*(\d{1,2}\.\d{1,2}\.\d{4})\s*)?")


def _period_bounds(period):
    """"дд.мм.рррр" / "дд.мм.рррр-дд.мм.рррр" -> (початок, кінець чи None).
    Нерозпізнаний текст лишається в "Початок" як є - тоді книга при читанні
    покаже помилку саме в цьому рядку, а не загубить запис."""
    match = _PERIOD_RE.fullmatch(period) if isinstance(period, str) else None
    if match is None:
        return (str(period) if period is not None else None), None
    return match.group(1), match.group(2)


def _as_list(value):
    if value is None:
        return []
    return [value] if isinstance(value, str) else list(value)


def _general_values(data):
    unit = data.get("unit", {})
    groups = data.get("groups", {})
    values = {key: unit.get(key) for key in UNIT_KEYS}
    values.update({key: groups.get(key) for key in ("SPECIAL_TASK_GROUP", "BCHS_SIGNAL_GROUP_NAME", "REPORTS_SIGNAL_GROUP_NAME")})
    values["INFORMATION_UNIT_KEEP_FILE_NAME"] = data.get("INFORMATION_UNIT_KEEP_FILE_NAME")
    values["BRIGADE_MILITARY_UNITS"] = _as_list(data.get("BRIGADE_MILITARY_UNITS"))
    return values


def _review_rows(data):
    """Обидва списки виключень ручної перевірки - в один аркуш: рядок на пару
    (дата, ПІБ), а колонки кажуть, з якого файлу її прибрати."""
    rows = {}
    for key, flag in (("EXCLUDE_FROM_REVIEW", "review"), ("EXCLUDE_FROM_PAYMENTS_REVIEW", "payments")):
        for entry in _as_list(data.get(key)):
            entry = entry if isinstance(entry, dict) else {"name": str(entry)}
            row = rows.setdefault((entry.get("date"), entry.get("name")), {
                "date": entry.get("date"), "name": entry.get("name"), "review": False, "payments": False,
            })
            row[flag] = True
    return list(rows.values())


def _sections(data):
    """{таблиця: sb.Section} - усі таблиці книги з даними data (статусів у data
    немає - стандартні)."""
    data = with_default_statuses(data)
    labels = dict(BOOKS)
    ignore_rows = []
    for key, entries in (data.get("IGNORE_LISTS") or {}).items():
        for entry in _as_list(entries):
            start, end = _period_bounds(entry.get("period"))
            ignore_rows.append({"book": labels.get(key, key), "start": start, "end": end, "name": entry.get("name")})
    # Колишній data.json мав тут {"name", "days", "color"} - лишається лише ПІБ.
    excluded_rows = [
        {"name": entry.get("name") if isinstance(entry, dict) else entry} for entry in _as_list(data.get("EXCLUDE_NAMES"))
    ]
    minimums = data.get("SUBDIVISION_MINIMUM_ON_30") or {}
    sections = {
        REVIEW_SHEET: sb.Section(REVIEW_SHEET, TABLE_HINTS[REVIEW_SHEET], REVIEW_COLUMNS, _review_rows(data)),
        IGNORE_SHEET: sb.Section(IGNORE_SHEET, TABLE_HINTS[IGNORE_SHEET], IGNORE_COLUMNS, ignore_rows, band_by="book"),
        ON_30_EXCLUDED_SHEET: sb.Section(ON_30_EXCLUDED_SHEET, TABLE_HINTS[ON_30_EXCLUDED_SHEET], ON_30_EXCLUDED_COLUMNS,
                                         excluded_rows),
        ABSENT_SHEET: sb.Section(ABSENT_SHEET, TABLE_HINTS[ABSENT_SHEET], ABSENT_COLUMNS, [
            {"name": name} for name in _as_list(data.get("EXCLUDE_ABSENT_FROM_INFORMATION_UNIT"))
        ]),
        STATUSES_SHEET: sb.Section(STATUSES_SHEET, TABLE_HINTS[STATUSES_SHEET], STATUS_COLUMNS, [
            {**row, "code": row.get("code") or row["status"], "_dim": ("code",)} for row in data["STATUSES"]
        ]),
        OVERRIDES_SHEET: sb.Section(OVERRIDES_SHEET, TABLE_HINTS[OVERRIDES_SHEET], OVERRIDE_COLUMNS,
                                    data["PAYMENT_STATUS_OVERRIDES"], band_by="status"),
        PRIORITY_SHEET: sb.Section(PRIORITY_SHEET, TABLE_HINTS[PRIORITY_SHEET], PRIORITY_COLUMNS, data["PAYMENT_STATUS_PRIORITY"]),
        GENERAL_SHEET: sb.Section(GENERAL_SHEET, TABLE_HINTS[GENERAL_SHEET], settings=GENERAL_SETTINGS,
                                  values=_general_values(data)),
        SUBDIVISIONS_SHEET: sb.Section(SUBDIVISIONS_SHEET, TABLE_HINTS[SUBDIVISIONS_SHEET], SUBDIVISION_COLUMNS, [
            {"name": name, "min_30": minimums.get(name)} for name in _as_list(data.get("company_sections", {}).get("SEQUENCE"))
        ]),
    }
    for key, table in sr.RULE_SHEETS.items():
        sections[table] = sr.rule_section(key, data[key])
    return sections


def _write_instructions(workbook):
    contents = [
        (sheet_name, color, [(table, TABLE_HINTS[table].split(". ")[0] + ".") for table in tables])
        for sheet_name, _title, _hint, color, tables in BOOK_SHEETS
    ]
    sb.write_instructions(workbook, INSTRUCTIONS_TITLE, INSTRUCTIONS_INTRO, INSTRUCTIONS_TASKS, contents, INSTRUCTIONS_TIPS)


def write_settings(path, data):
    """Словник форми data.json -> нова книга path (наявний файл замінюється).
    Статусів у data немає - стандартні (utils/default_statuses.py)."""
    sections = _sections(data)
    workbook = sb.new_workbook()
    for sheet_name, title, hint, color, tables in BOOK_SHEETS:
        sb.write_sections(workbook, sheet_name, [sections[table] for table in tables], title=title, hint=hint, tab_color=color)
    _write_instructions(workbook)
    sb.save_workbook(workbook, path)


def _normalized(value):
    """Значення для порівняння data.json з книгою: книга обрізає пробіли на
    краях тексту й зберігає перенос рядка як "\n"."""
    if isinstance(value, str):
        return value.replace("\r\n", "\n").strip()
    if isinstance(value, dict):
        return {key: _normalized(item) for key, item in value.items()}
    if isinstance(value, (list, tuple)):
        return [_normalized(item) for item in value]
    return value


def _expected_from_legacy(data):
    """data.json у тій формі, яку дає read_settings: невикористаний
    company_sections.MANAGEMENT відкинуто, порожні необов'язкові параметри не
    записуються, статусів і мінімумів на 30 data.json не мав - у книзі
    стандартні й порожні. Ліміту днів категорії 100 більше немає, а з
    EXCLUDE_NAMES ("Не входять у мінімум на 30") лишаються ПІБ."""
    expected = with_default_statuses(json.loads(json.dumps(data, ensure_ascii=False)))
    expected["company_sections"] = {"SEQUENCE": _as_list(expected.get("company_sections", {}).get("SEQUENCE"))}
    expected["groups"] = {key: value for key, value in expected.get("groups", {}).items() if value}
    expected["EXCLUDE_ABSENT_FROM_INFORMATION_UNIT"] = _as_list(expected.get("EXCLUDE_ABSENT_FROM_INFORMATION_UNIT"))
    for key in ("EXCLUDE_NAMES", "EXCLUDE_FROM_PAYMENTS_REVIEW", "EXCLUDE_FROM_REVIEW"):
        expected[key] = _as_list(expected.get(key))
    expected["EXCLUDE_NAMES"] = [entry.get("name") if isinstance(entry, dict) else entry for entry in expected["EXCLUDE_NAMES"]]
    expected.pop("CONST_PAYMENT_CATEGORY_100_MAX_DAYS", None)
    expected["SUBDIVISION_MINIMUM_ON_30"] = expected.get("SUBDIVISION_MINIMUM_ON_30") or {}
    ignore_lists = expected.get("IGNORE_LISTS") or {}
    expected["IGNORE_LISTS"] = {
        key: [{**entry, "period": "".join(str(entry.get("period", "")).split())} for entry in _as_list(ignore_lists.get(key))]
        for key, _label in BOOKS
    }
    if not expected.get("BRIGADE_MILITARY_UNITS"):
        expected.pop("BRIGADE_MILITARY_UNITS", None)
    else:
        expected["BRIGADE_MILITARY_UNITS"] = _as_list(expected["BRIGADE_MILITARY_UNITS"])
    return expected


def migration_differences(data, settings):
    """Ключі data.json, значення яких у книзі (settings - read_settings) не
    збіглося. Порожній список - перенесено без втрат."""
    expected = _normalized(_expected_from_legacy(data))
    actual = _normalized(settings)
    return sorted(key for key in set(expected) | set(actual) if expected.get(key) != actual.get(key))


def migrate_legacy_json(json_path, settings_path):
    """Колишній resources/data.json -> книга settings_path. Повертає
    (словник data.json, ключі, що не збіглися після читання книги назад)."""
    with open(json_path, encoding="utf-8") as json_file:
        data = json.load(json_file)
    write_settings(settings_path, data)
    return data, migration_differences(data, read_settings(settings_path))


def _with_equivalent_notes(data):
    """Групи "Рівнозначні статуси" без довідки (книга, записана до її появи) -
    з довідкою стандартних груп (utils/default_statuses.py)."""
    notes = {
        frozenset(_status_norm(str(status)) for status in row["statuses"]): row["note"]
        for row in default_statuses.default_rule_data()["EQUIVALENT_STATUSES"]
    }
    rows = [
        {**row, "note": row.get("note") or notes.get(frozenset(_status_norm(str(status)) for status in row["statuses"]), "")}
        for row in data["EQUIVALENT_STATUSES"]
    ]
    return {**data, "EQUIVALENT_STATUSES": rows}


# ---------------------------------------------------------------- оновлення книги на місці
#
# Книга теперішнього вигляду, записана попередньою версією програми, при
# запуску оновлюється на місці (_update_in_place): застаріле прибирається,
# нове додається, решта книги лишається як була. Кожне оновлення - функція
# (книга) -> що змінено (для повідомлення) чи None, якщо міняти нічого.


def _drop_obsolete_rows(workbook, table, obsolete):
    """Рядки таблиці параметрів table, яких більше немає (obsolete - {параметр:
    назва в книзі}), - геть з книги. Повертає опис зміни чи None."""
    area = sb.find_area(workbook, *_at(table), sb.KEY_VALUE_COLUMNS)
    if area is None:
        return None
    rows = {row: area.text(row, "key") for row in area.rows() if area.text(row, "key") in obsolete}
    if not rows or not sb.rebuild_rows(area, [(row, {}) for row in area.rows() if row not in rows]):
        return None
    names = ", ".join(f"«{obsolete[key]}»" for key in rows.values())
    return (f"аркуш «{PLACE[table]}», таблиця «{table}»: прибрано {'рядок' if len(rows) == 1 else 'рядки'} {names} - "
            "цього правила більше немає")


def _drop_obsolete_settings(workbook):
    """Рядки параметрів, яких більше немає (OBSOLETE_SETTINGS), - геть з
    таблиці "Загальні". Реальний випадок: "Ліміт днів категорії 100" лишався
    в книзі й після того, як правило зникло."""
    return _drop_obsolete_rows(workbook, GENERAL_SHEET, OBSOLETE_SETTINGS)


def _drop_obsolete_groups(workbook):
    """Рядки "Групи статусів", яких більше немає (OBSOLETE_GROUPS), - геть з книги."""
    return _drop_obsolete_rows(workbook, sr.GROUPS_SHEET, OBSOLETE_GROUPS)


def _add_minimum_on_30_column(workbook):
    """Таблиця "Підрозділи" без колонки "Мінімум на 30" (книга, записана до
    правила мінімуму на 30) - з цією колонкою, порожньою: вписує її користувач."""
    column = next(column for column in SUBDIVISION_COLUMNS if column.header == MINIMUM_ON_30_HEADER)
    area = sb.find_area(workbook, *_at(SUBDIVISIONS_SHEET), SUBDIVISION_COLUMNS)
    if area is None or column.key in area.positions or not sb.add_column(area, column):
        return None
    sb.set_hint(area, TABLE_HINTS[SUBDIVISIONS_SHEET])
    return (f"аркуш «{PLACE[SUBDIVISIONS_SHEET]}», таблиця «{SUBDIVISIONS_SHEET}»: додано колонку «{MINIMUM_ON_30_HEADER}» - "
            "впишіть, скільки людей кожного підрозділу мають бути на 30 (порожньо - підрозділ не перевіряється)")


def _rename_legacy_excluded_table(workbook):
    """Таблиця "■ Ліміт категорії 100" (книга, записана до правила мінімуму на
    30) стає "■ Не входять у мінімум на 30": ті самі ПІБ і нова підказка, а
    колонки "Днів" і "Колір" (колишній ліміт днів категорії 100) зникають."""
    sheet_name = PLACE[ON_30_EXCLUDED_SHEET]
    if sb.has_table(workbook, sheet_name, ON_30_EXCLUDED_SHEET):
        return None
    area = sb.find_area(workbook, sheet_name, LEGACY_ON_30_EXCLUDED_SHEET, LEGACY_ON_30_EXCLUDED_COLUMNS)
    if area is None or area.band_row is None:
        return None
    dropped = [key for key in ("days", "color") if key in area.positions]
    headers = [f"«{area.columns[key].header}»" for key in dropped]
    if not sb.drop_columns(area, dropped):
        return None
    sb.rename_band(area, LEGACY_ON_30_EXCLUDED_SHEET, ON_30_EXCLUDED_SHEET)
    sb.set_hint(area, TABLE_HINTS[ON_30_EXCLUDED_SHEET])
    removed = f"; {'колонку' if len(headers) == 1 else 'колонки'} {' і '.join(headers)} прибрано" if headers else ""
    return f"аркуш «{sheet_name}»: таблиця «{LEGACY_ON_30_EXCLUDED_SHEET}» тепер «{ON_30_EXCLUDED_SHEET}» (ті самі ПІБ{removed})"


def _drop_legacy_combined_category(workbook):
    """Категорії LEGACY_COMBINED_CATEGORY більше немає - книга стає такою, як
    її читає _without_legacy_combined_category: рядок самої категорії в
    "Статуси" і заміни на неї в "Заміни для виплат" зникають, заміни на неї в
    колонках виплат "Статуси" - порожні, а в "Пріоритет статусів" і "Групи
    статусів" вона - три статуси LEGACY_COMBINED_STATUSES."""
    changed = False
    area = sb.find_area(workbook, *_at(STATUSES_SHEET), STATUS_COLUMNS)
    if area is not None:
        dropped = {row for row in area.rows() if _is_legacy_combined(area.text(row, "code") or area.text(row, "status"))}
        cleared = {row: {key: None for key in ("payment", "fallback") if _is_legacy_combined(area.text(row, key))}
                   for row in area.rows() if row not in dropped}
        cleared = {row: values for row, values in cleared.items() if values}
        if dropped or cleared:
            changed |= sb.rebuild_rows(area, [(row, cleared.get(row, {})) for row in area.rows() if row not in dropped])
    area = sb.find_area(workbook, *_at(OVERRIDES_SHEET), OVERRIDE_COLUMNS)
    if area is not None:
        dropped = {row for row in area.rows()
                   if any(_is_legacy_combined(area.text(row, key)) for key in ("status", "unit_status", "value"))}
        if dropped:
            changed |= sb.rebuild_rows(area, [(row, {}) for row in area.rows() if row not in dropped])
    area = sb.find_area(workbook, *_at(PRIORITY_SHEET), PRIORITY_COLUMNS)
    if area is not None:
        keys = ("first", "second", "winner")
        rows = {row: {key: status_value(area.text(row, key)) for key in keys} for row in area.rows()
                if any(area.text(row, key) for key in keys)}
        legacy = {row for row, values in rows.items() if any(map(_is_legacy_combined, values.values()))}
        if legacy:
            expanded = _expand_legacy_priority(rows.items())
            layout = []
            for row in area.rows():
                if row not in legacy:
                    layout.append((row, {}))
                    continue
                layout.extend(
                    (row, {key: value for key, value in values.items() if _is_legacy_combined(rows[row][key])})
                    for source, values in expanded if source == row
                )
            changed |= sb.rebuild_rows(area, layout)
    area = sb.find_area(workbook, sr.PLACE[sr.GROUPS_SHEET], sr.GROUPS_SHEET, sb.KEY_VALUE_COLUMNS)
    if area is not None:
        for row in area.rows():
            items = sb.split_list(area.text(row, "value"))
            if any(map(_is_legacy_combined, items)):
                sb.set_cells(area, row, {"value": ", ".join(str(item) for item in _instead_of_legacy(items))})
                changed = True
    if not changed:
        return None
    statuses = ", ".join(LEGACY_COMBINED_STATUSES[:-1]) + f" та {LEGACY_COMBINED_STATUSES[-1]}"
    return (f"аркуші «{STATUSES_BOOK_SHEET}» і «{PAYMENTS_BOOK_SHEET}»: прибрано категорію {LEGACY_COMBINED_CATEGORY} - "
            f"{statuses} тепер окремі статуси")


def _add_missing_addon_rows(workbook):
    """Рядки ADDON_ROWS_ADDED_LATER, яких у таблиці "Звірка з addons" ще немає,
    - у перший порожній рядок під записами таблиці (а немає такого - під
    таблицею, якщо там є місце): там, де їх і читає _with_addon_rows_added_later."""
    area = sb.find_area(workbook, *_at(sr.ADDONS_SHEET), sr.ADDON_COLUMNS)
    if area is None:
        return None
    filled = [row for row in area.rows() if area.text(row, "status")]
    present = {
        (_status_norm(status_value(area.text(row, "status"))),
         sb.parse_value(area.sheet.cell(row=row, column=area.positions["required"]).value, sb.BOOL, "", False))
        for row in filled
    }
    added = []
    for status, book, sheet, required in _missing_addon_rows(present):
        values = {"status": status, "book": sr.ADDON_BOOK_LABELS[book], "sheet": sheet, "required": required}
        if not _put_below_entries(area, filled, values):
            break
        added.append(f"«{status}» - {sr.ADDON_BOOK_LABELS[book]}, аркуш «{sheet}», завжди")
    if not added:
        return None
    return f"аркуш «{PLACE[sr.ADDONS_SHEET]}», таблиця «{sr.ADDONS_SHEET}»: додано {', '.join(added)}"


def _put_below_entries(area, filled, values):
    """values - у перший порожній рядок під записами таблиці area (filled -
    її заповнені рядки; новий додається туди ж), а немає такого - новим рядком
    під таблицею, якщо там є місце. False - місця немає."""
    last_filled = filled[-1] if filled else area.header_row
    free = next((row for row in area.rows()
                 if row > last_filled and all(sb.is_blank(cell.value) for cell in area.sheet[row][:area.width])), None)
    if free is not None:
        sb.set_cells(area, free, values)
    elif not sb.append_row(area, values):
        return False
    filled.append(free if free is not None else area.last_row)
    return True


def _add_missing_conflict_rows(workbook):
    """Рядки CONFLICT_ROWS_ADDED_LATER, пар яких у таблиці "Конфлікт у рапортах"
    ще немає, - під записами таблиці (_put_below_entries): там, де їх і читає
    _with_conflict_rows_added_later."""
    area = sb.find_area(workbook, *_at(sr.REPORT_CONFLICTS_SHEET), sr.CONFLICT_COLUMNS)
    if area is None:
        return None
    filled = [row for row in area.rows() if area.text(row, "first") or area.text(row, "second")]
    present = {_conflict_pair(area.text(row, "first"), area.text(row, "second")) for row in filled}
    added = []
    for first, second, winner in _missing_conflict_rows(present):
        if not _put_below_entries(area, filled, {"first": first, "second": second, "winner": winner}):
            break
        added.append(f"«{first} | {second} | {winner}»")
    if not added:
        return None
    return (f"аркуш «{PLACE[sr.REPORT_CONFLICTS_SHEET]}», таблиця «{sr.REPORT_CONFLICTS_SHEET}»: "
            f"додано {', '.join(added)}")


def _add_missing_heading_rows(workbook):
    """Рядки HEADING_ROWS_ADDED_LATER, яких у таблиці "Заголовки рапорту" ще
    немає (_missing_heading_rows), - під записами таблиці: там, де їх і читає
    _with_heading_rows_added_later."""
    area = sb.find_area(workbook, *_at(sr.HEADINGS_SHEET), sr.HEADING_COLUMNS)
    if area is None:
        return None
    filled = [row for row in area.rows() if area.text(row, "keyword") or area.text(row, "status")]
    present = {" ".join(area.text(row, "keyword").lower().split()) for row in filled}
    added = []
    for keyword, status in _missing_heading_rows(present):
        if not _put_below_entries(area, filled, {"keyword": keyword, "status": status}):
            break
        added.append(f"«{keyword} | {status}»")
    if not added:
        return None
    return f"аркуш «{PLACE[sr.HEADINGS_SHEET]}», таблиця «{sr.HEADINGS_SHEET}»: додано {', '.join(added)}"


def _add_missing_status_payments(workbook):
    """Значення STATUS_PAYMENTS_ADDED_LATER - у порожню клітинку "Записати
    завжди" рядка свого статусу таблиці "Статуси": там, де його й читає
    _with_status_payments_added_later."""
    area = sb.find_area(workbook, *_at(STATUSES_SHEET), STATUS_COLUMNS)
    if area is None or "payment" not in area.positions:
        return None
    added = []
    for row in area.rows():
        code = area.text(row, "code") if "code" in area.positions else ""
        code = code or area.text(row, "status")
        payment = _status_payment_added_later(code) if code else None
        if payment is None or area.text(row, "payment"):
            continue
        sb.set_cells(area, row, {"payment": payment})
        added.append(f"«{code}» - {payment}")
    if not added:
        return None
    header = next(column.header for column in STATUS_COLUMNS if column.key == "payment")
    return f"аркуш «{PLACE[STATUSES_SHEET]}», таблиця «{STATUSES_SHEET}», колонка «{header}»: {', '.join(added)}"


def _add_missing_status_rows(workbook):
    """Рядки STATUS_ROWS_ADDED_LATER, яких у таблиці "Статуси" ще немає, - під
    записами таблиці (_put_below_entries), з кольором заливки: там, де їх і
    читає _with_status_rows_added_later."""
    area = sb.find_area(workbook, *_at(STATUSES_SHEET), STATUS_COLUMNS)
    if area is None:
        return None
    keys = [key for key in ("status", "code") if key in area.positions]
    filled = [row for row in area.rows() if any(area.text(row, key) for key in keys)]
    present = {_status_norm(area.text(row, key)) for row in filled for key in keys if area.text(row, key)}
    added = []
    for code in _missing_status_rows(present):
        row = _status_row_added_later(code)
        values = {key: row[key] for key in ("status", "code", "meaning", "payment", "fallback") if row[key] is not None}
        if not _put_below_entries(area, filled, values):
            break
        if row["color"] and "color" in area.positions:
            area.sheet.cell(row=filled[-1], column=area.positions["color"]).fill = PatternFill(
                "solid", start_color=row["color"], end_color=row["color"])
        added.append(f"«{row['status']}» ({row['meaning']})")
    if not added:
        return None
    return f"аркуш «{PLACE[STATUSES_SHEET]}», таблиця «{STATUSES_SHEET}»: додано {', '.join(added)}"


def _add_missing_override_rows(workbook):
    """Рядки OVERRIDE_ROWS_ADDED_LATER, пар яких у таблиці "Заміни для виплат"
    ще немає, - під записами таблиці (_put_below_entries): там, де їх і читає
    _with_override_rows_added_later."""
    area = sb.find_area(workbook, *_at(OVERRIDES_SHEET), OVERRIDE_COLUMNS)
    if area is None:
        return None
    filled = [row for row in area.rows() if area.text(row, "status") or area.text(row, "unit_status")]
    present = {_override_pair(area.text(row, "status"), area.text(row, "unit_status")) for row in filled}
    added = []
    for status, unit_status, value in _missing_override_rows(present):
        if not _put_below_entries(area, filled, {"status": status, "unit_status": unit_status, "value": value}):
            break
        added.append(f"«{status} | {unit_status} | {value}»")
    if not added:
        return None
    return f"аркуш «{PLACE[OVERRIDES_SHEET]}», таблиця «{OVERRIDES_SHEET}»: додано {', '.join(added)}"


def _add_missing_status_groups(workbook):
    """Групи статусів, що з'явились у новій версії програми
    (sr.GROUPS_ADDED_LATER), - рядком у кінці таблиці "Групи статусів" зі
    стандартними статусами (і без рядка вони читаються так само - read_statuses)."""
    area = sb.find_area(workbook, *_at(sr.GROUPS_SHEET), sb.SETTING_COLUMNS)
    if area is None:
        return None
    present = {area.text(row, "key") for row in area.rows()}
    defaults = default_statuses.default_rule_data()["STATUS_GROUPS"]
    added = []
    for setting in sr.GROUP_SETTINGS:
        if setting.key in present or setting.key not in sr.GROUPS_ADDED_LATER:
            continue
        value = ", ".join(str(item) for item in defaults[setting.key])
        if not sb.append_row(area, {"label": setting.label, "value": value, "note": setting.note, "key": setting.key}):
            break
        added.append(f"«{setting.label}» ({value})")
    if not added:
        return None
    return (f"аркуш «{PLACE[sr.GROUPS_SHEET]}», таблиця «{sr.GROUPS_SHEET}»: додано {'рядок' if len(added) == 1 else 'рядки'} "
            f"{', '.join(added)}")


def _refresh_outdated_texts(workbook):
    """"Що означає" з OUTDATED_MEANINGS і пояснення з OUTDATED_GROUP_NOTES -
    теперішніми текстами."""
    notes = {setting.key: setting.note for setting in sr.GROUP_SETTINGS}
    changed = []
    for table, columns, id_key, text_key, outdated, current in (
            (STATUSES_SHEET, STATUS_COLUMNS, "code", "meaning", OUTDATED_MEANINGS, default_statuses.STATUS_MEANINGS),
            (sr.GROUPS_SHEET, sb.SETTING_COLUMNS, "key", "note", OUTDATED_GROUP_NOTES, notes)):
        area = sb.find_area(workbook, *_at(table), columns)
        for row in area.rows() if area is not None else ():
            key = area.text(row, id_key)
            if area.text(row, text_key) in outdated.get(key, ()):
                sb.set_row_text(area, row, text_key, current[key])
                changed.append(f"«{key}»")
    return f"теперішні пояснення - {', '.join(changed)}" if changed else None


def _rename_legacy_ignore_table(workbook):
    """Таблиця "■ Ігнорування addons" (книга, записана, коли там були лише
    книги addons) стає "■ Ігнорування розбіжностей" з новою підказкою, а
    колонка "Книга" - "Звірка" (ті самі записи)."""
    sheet_name = PLACE[IGNORE_SHEET]
    if sb.has_table(workbook, sheet_name, IGNORE_SHEET):
        return None
    area = sb.find_area(workbook, sheet_name, LEGACY_IGNORE_SHEET, IGNORE_COLUMNS)
    if area is None or area.band_row is None or "book" not in area.positions:
        return None
    sb.rename_band(area, LEGACY_IGNORE_SHEET, IGNORE_SHEET)
    sb.set_hint(area, TABLE_HINTS[IGNORE_SHEET])
    sb.rename_header(area, "book")
    return (f"аркуш «{sheet_name}»: таблиця «{LEGACY_IGNORE_SHEET}» тепер «{IGNORE_SHEET}», колонка «Книга» - "
            f"«{IGNORE_COLUMNS[1].header}» (ті самі записи)")


def _add_missing_ignore_books(workbook):
    """Звірки, що з'явились у новій версії програми (BOOKS, напр. ОБЛІК ППП,
    "Рапорти підрозділів"), - у випадному списку й примітці колонки "Звірка"
    таблиці "Ігнорування розбіжностей" (читається книга й без цього:
    _book_key); підказка таблиці й примітки решти колонок - теперішні (що
    означають дати для звірок підрозділів)."""
    area = sb.find_area(workbook, *_at(IGNORE_SHEET), IGNORE_COLUMNS)
    if area is None or "book" not in area.positions:
        return None
    changed = sb.set_choices(area, "book")
    changed = sb.set_hint(area, TABLE_HINTS[IGNORE_SHEET]) or changed
    for key in area.positions:
        changed = sb.set_note(area, key) or changed
    if not changed:
        return None
    return (f"аркуш «{PLACE[IGNORE_SHEET]}», таблиця «{IGNORE_SHEET}»: у списку «{IGNORE_COLUMNS[1].header}» - "
            f"{', '.join(label for _key, label in BOOKS)}; підказка й примітки колонок - теперішні")


_BOOK_UPDATES = (_drop_obsolete_settings, _add_minimum_on_30_column, _rename_legacy_excluded_table,
                 _drop_legacy_combined_category, _drop_obsolete_groups, _add_missing_status_groups,
                 _rename_legacy_ignore_table, _add_missing_ignore_books, _add_missing_addon_rows, _add_missing_conflict_rows,
                 _add_missing_heading_rows, _add_missing_status_payments, _add_missing_override_rows,
                 _add_missing_status_rows, _refresh_outdated_texts)


def _rewrite_instructions(workbook):
    """Аркуш "Інструкція" (його пише програма, код не читає) - заново: у ньому
    назви таблиць і що в них, а посилання ведуть на теперішні рядки смуг.
    Аркуша немає (користувач видалив) - так і лишається."""
    sheet = sb.find_sheet(workbook, sb.INSTRUCTIONS_SHEET)
    if sheet is None:
        return
    workbook.remove(sheet)
    workbook._settings_sections = sb.band_rows(workbook, BOOK_TABLES)
    _write_instructions(workbook)


def _reads_the_same(path, data):
    try:
        return read_settings(path) == data
    except sb.SettingsError:
        return False


def _update_in_place(settings_path, data):
    """Книга теперішнього вигляду, записана попередньою версією програми,
    оновлюється на місці (_BOOK_UPDATES) - без копії "(до оновлення)" і без
    жодного повідомлення (рішення користувача: зелене "книгу оновлено" лише
    заважало). Книга замінюється, лише якщо, прочитана назад, дає ті самі
    налаштування data (read_settings): програма й так читає застаріле як нове.
    Книга відкрита в Excel чи щось пішло не так - книга лишається як була,
    спроба - при наступному запуску. Повертає, що змінено в книзі ([] - нічого)."""
    try:
        workbook = sb.load_editable(settings_path)
        changes = [change for update in _BOOK_UPDATES if (change := update(workbook))]
        if not changes:
            return []
        _rewrite_instructions(workbook)
        saved = sb.save_checked(workbook, settings_path, lambda path: _reads_the_same(path, data))
    except Exception:  # оновлення - не головне: книга читається й так
        return []
    return changes if saved else []


def _upgrade_layout(settings_path, data):
    """Книга не в теперішньому вигляді (кожна таблиця - на власному аркуші, чи
    якихось таблиць статусів ще немає) один раз переписується в теперішній:
    ті самі дані, відсутні таблиці статусів - стандартні. Копія колишньої книги
    лишається поруч ("... (до оновлення).xlsx"); якщо переписана книга, прочитана
    назад, у чомусь не збіглася - колишня повертається на місце. Книга відкрита
    в Excel - спроба при наступному запуску. Книга теперішнього вигляду не
    переписується, а лише оновлюється на місці (_update_in_place). Повертає
    дані для constants.py."""
    upgraded = _with_equivalent_notes(with_default_statuses(data))
    missing = missing_book_tables(settings_path)
    if not missing:
        _update_in_place(settings_path, data)
        return upgraded
    # Таблиця, якої програма не знає (назву змінено), при переписуванні зникла б
    # разом з даними - тоді книга не переписується (sb.check_before_rewrite).
    unknown = sb.unknown_bands(settings_path, BOOK_TABLES + LEGACY_TABLES)
    if not sb.check_before_rewrite(settings_path, missing, unknown):
        return upgraded
    # Копія, що лишилась від попереднього оновлення, не перезаписується.
    backup = sb.free_backup_path(settings_path)
    try:
        shutil.copy2(settings_path, backup)
        # Запис атомарний (sb.save_workbook): не вдався - книга та сама.
        write_settings(settings_path, upgraded)
    except (sb.SettingsError, OSError) as error:
        print_red(f"Вигляд {settings_path} не оновлено ({error}) - спробую при наступному запуску.")
        return upgraded
    try:
        read_back = read_settings(settings_path)
    except sb.SettingsError:
        read_back = None
    if read_back != upgraded:
        os.replace(backup, settings_path)
        print_red(f"{settings_path}: оновлена книга не збіглася з колишньою - колишню повернуто, вигляд не змінено.")
        return upgraded
    print_green(
        f"{settings_path}: книгу переведено на новий вигляд (кілька таблиць на аркуші, дані ті самі). "
        f"Копія колишньої - {backup}."
    )
    return upgraded


def _migrate_or_stop(legacy_json_path, settings_path):
    """migrate_legacy_json з поясненням для користувача (sb.stop), якщо щось
    не так. Реальний випадок: у старому data.json не було "Ліміт днів
    категорії 100" - книгу записано, а прочитати назад не вдалося, і
    користувач бачив лише червоне "Програма завершилась з помилкою"."""
    try:
        _data, differences = migrate_legacy_json(legacy_json_path, settings_path)
    except sb.SettingsError as error:
        if os.path.isfile(settings_path):
            raise sb.stop(
                f"Налаштування з {legacy_json_path} перенесено в {settings_path}, але одне значення треба вписати "
                f"вручну (у старому data.json його не було або воно неправильне):\n{error}",
                sb.fix_in_book_steps(settings_path),
            ) from error
        raise _legacy_json_stop(legacy_json_path, settings_path, error) from error
    except OSError as error:
        raise sb.stop(
            f"Не вдалося перенести {legacy_json_path} у {settings_path}: {error}",
            (f"Закрийте {sb.SETTINGS_FILE_NAME} і data.json, якщо вони відкриті.", "Запустіть програму ще раз."),
        ) from error
    except ValueError as error:
        raise _legacy_json_stop(legacy_json_path, settings_path, error) from error
    if differences:
        print_red(
            f"Налаштування перенесено з {legacy_json_path} у {settings_path}, але не все збіглося: "
            f"{', '.join(differences)}. data.json лишено - перевірте ці розділи книги."
        )
    else:
        os.remove(legacy_json_path)
        print_green(
            f"Налаштування перенесено з {legacy_json_path} у {settings_path} без втрат, data.json видалено. "
            "Далі редагуйте книгу Excel."
        )


def _legacy_json_stop(legacy_json_path, settings_path, error):
    return sb.stop(
        f"Не вдалося перенести {legacy_json_path} у {settings_path}: {error}",
        (f"Виправте {legacy_json_path} (відкривається Блокнотом) або видаліть його й створіть книгу-зразок: "
         "python resources_example/generate_sample.py (з теки generator_timesheet) і впишіть у неї свої дані.",
         "Запустіть програму ще раз."),
    )


def load_settings(settings_path, legacy_json_path=None):
    """Словник налаштувань для constants.py. Книги ще немає, а є колишній
    data.json - спершу переносить його в книгу (одноразово, _migrate_or_stop).
    Якщо книга, прочитана назад, збігається з data.json, data.json видаляється
    (дані вже в книзі); інакше лишається, а користувач бачить, які розділи не
    збіглися. Немає ні того, ні іншого, чи книга з помилкою - програма
    зупиняється з червоним поясненням, що зробити (sb.stop)."""
    if not os.path.isfile(settings_path):
        if legacy_json_path and os.path.isfile(legacy_json_path):
            _migrate_or_stop(legacy_json_path, settings_path)
        else:
            raise sb.stop(
                f"Немає файлу налаштувань {settings_path}.",
                ("Створіть зразок: python resources_example/generate_sample.py (з теки generator_timesheet).",
                 "Впишіть у нього дані свого підрозділу.", "Запустіть програму ще раз."),
            )
    try:
        data = read_settings(settings_path)
    except sb.SettingsError as error:
        raise sb.stop(f"У книзі налаштувань помилка:\n{error}", sb.fix_in_book_steps(settings_path)) from error
    return _upgrade_layout(settings_path, data)


@contextmanager
def stop_on_invalid_settings(settings_path):
    """Помилка значення книги, яку constants.py знаходить під час імпорту
    (ValueError, текст починається з назви книги - source_of), - червоне
    пояснення з кроками (sb.stop) замість трасування Python. Інші помилки -
    як були."""
    try:
        yield
    except ValueError as error:
        if not str(error).startswith(sb.SETTINGS_FILE_NAME):
            raise
        raise sb.stop(f"У книзі налаштувань помилка:\n{error}", sb.fix_in_book_steps(settings_path)) from error

