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
from datetime import datetime, timedelta


from utils import default_statuses
from utils import settings_book as sb
from utils import status_rules as sr
from utils.logging_utils import print_green, print_red, print_yellow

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
# читається так само (TABLE_ALIASES).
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

_REVIEW_GROUP = "Не показувати на аркуші ручної перевірки"
# Таблиці аркуша "Люди" мають спільні колонки аркуша, тож скрізь "ПІБ" -
# першою колонкою (однакова ширина), а вужчі - праворуч.
REVIEW_COLUMNS = (
    sb.Column("name", "ПІБ", nonempty=True, width=40),
    sb.Column("date", "Дата", sb.DATE, nonempty=True, width=13,
              note="Колонка «Дата» аркуша «Ручна перевірка» в mis_match.xlsx."),
    sb.Column("review", "ОБЛІК (стройовий)", sb.BOOL, default=True, width=19, group=_REVIEW_GROUP,
              note="Так (чи порожньо) - не показувати на аркуші «Ручна перевірка»."),
    sb.Column("payments", "ОБЛІК для виплат", sb.BOOL, default=True, width=19, group=_REVIEW_GROUP,
              note="Так (чи порожньо) - не показувати на аркуші «Ручна перевірка виплат»."),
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
    ("BCHS", "Розбіжності БЧС"),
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
# Аркуш "Розрахунок" книги (прохання користувача 29.12.2026: не позначати людей
# щоразу): сума й кого позначити на аркуші "Розрахунок" ОБЛІК.xlsx.
CALCULATION_SUM_SHEET = "Сума розрахунку"
CALCULATION_PEOPLE_SHEET = "Кого позначати"
CALCULATION_SETTINGS = (
    sb.Setting("CALCULATION_SUM", sb.NUMBER_TEXT, required=False, label="Сума, грн",
               note="Порожньо - впишете суму прямо в ОБЛІК.xlsx."),
)
CALCULATION_COLUMNS = (
    sb.Column("name", "ПІБ", nonempty=True, width=40, note="Як в ОБЛІК - можна скопіювати з колонки ПІБ."),
)

PEOPLE_BOOK_SHEET = "Люди"
STATUSES_BOOK_SHEET = sr.STATUSES_BOOK_SHEET
PAYMENTS_BOOK_SHEET = "Виплати"
GENERAL_BOOK_SHEET = "Загальні"
CALCULATION_BOOK_SHEET = "Розрахунок"

# Таблиця -> аркуш, на якому вона лежить.
PLACE = {
    ON_30_EXCLUDED_SHEET: PEOPLE_BOOK_SHEET,
    ABSENT_SHEET: PEOPLE_BOOK_SHEET,
    IGNORE_SHEET: PEOPLE_BOOK_SHEET,
    REVIEW_SHEET: PEOPLE_BOOK_SHEET,
    CALCULATION_SUM_SHEET: CALCULATION_BOOK_SHEET,
    CALCULATION_PEOPLE_SHEET: CALCULATION_BOOK_SHEET,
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
    "CALCULATION_SUM": f'аркуш "{_label(CALCULATION_SUM_SHEET)}"',
    "CALCULATION_PEOPLE": f'аркуш "{_label(CALCULATION_PEOPLE_SHEET)}"',
}


def source_of(key):
    """'НАЛАШТУВАННЯ.xlsx, аркуш "..." (KEY)' - місце значення key для повідомлень."""
    place = SOURCES.get(key)
    return f"{sb.SETTINGS_FILE_NAME}, {place} ({key})" if place else f"{sb.SETTINGS_FILE_NAME} ({key})"


# Підказка під смугою кожної таблиці.
TABLE_HINTS = {
    REVIEW_SHEET: "Уже перевірені пари «дата + ПІБ»: їх не треба показувати на аркушах ручної перевірки в "
                  "mis_match.xlsx. «Так» у колонці - не показувати (порожньо - теж «Так»). Програма сама дописує "
                  "пару, коли на аркуші обрано «Ігнорувати» → «так».",
    IGNORE_SHEET: "Люди й дні, яких не показувати в output/mis_match.xlsx: на аркуші книги resources/addons, "
                  "«Рапорти підрозділів» чи «Відомості підрозділів» (обрана дата звірки), «Виплати - посада і ВЛК» "
                  "або «Розбіжності БЧС» (дні ОБЛІК для виплат). Програма сама дописує рядки, коли в mis_match.xlsx "
                  "обрано «Ігнорувати». "
                  "«Кінець» порожньо - лише день «Початку»; обидві дати включно. Рапорти й відомості звіряються лише "
                  "за обрану дату, тож їхні рядки з минулими датами можна видаляти.",
    ON_30_EXCLUDED_SHEET: "Люди, яких правило «мінімум людей підрозділу на 30» не стосується: у підрозділі "
                          "вони не рахуються, і їхні ПІБ в ОБЛІК для виплат не заливаються кольором 30.",
    ABSENT_SHEET: "Люди, яких підрозділи можуть не подавати у файлах БЧС (напр. довготривале лікування): для них немає "
                  "запису «Немає в жодному файлі information_unit».",
    CALCULATION_SUM_SHEET: "Сума, яку аркуш «Розрахунок» в ОБЛІК.xlsx ділить між позначеними людьми.",
    CALCULATION_PEOPLE_SHEET: "Кого на аркуші «Розрахунок» одразу позначити галочкою: ці люди стоятимуть угорі списку. "
                              "Решту можна позначити у файлі (це не зберігається).",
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
    (CALCULATION_BOOK_SHEET, "Розрахунок - яку суму й між ким ділити",
     "Заповнює аркуш «Розрахунок» в ОБЛІК.xlsx. " + _ROWS_HINT, sb.TAB_MONTHLY,
     (CALCULATION_SUM_SHEET, CALCULATION_PEOPLE_SHEET)),
    (STATUSES_BOOK_SHEET, "Статуси - назви, кольори, виплати, особливі статуси й звірка з addons",
     "Перша таблиця - усі статуси (перейменовують статус лише тут), друга - які статуси програма вважає статусом за "
     "замовчуванням, ВЛК, відпусткою тощо, решта - як Табель звіряється з книгами resources/addons. " + _ROWS_HINT,
     sb.TAB_REPORT, (STATUSES_SHEET, sr.GROUPS_SHEET, sr.ADDONS_SHEET, sr.EQUIVALENT_SHEET, sr.TRAINING_SHEET)),
    (PAYMENTS_BOOK_SHEET, "Виплати - що писати в ОБЛІК для виплат",
     "Заміни статусу, коли файли БЧС підрозділу його уточнюють, і пріоритет двох статусів на одну дату. " + _ROWS_HINT,
     sb.TAB_REPORT, (OVERRIDES_SHEET, PRIORITY_SHEET)),
    (sr.REPORTS_BOOK_SHEET, "Рапорти - як програма розпізнає щоденні рапорти",
     "Заголовки таблиць і речення рапорту, з яких програма бере статус, і що робити, коли рапорти на одну дату дали два "
     "різні статуси. Змінюйте обережно. " + _ROWS_HINT, sb.TAB_TEXTS,
     (sr.HEADINGS_SHEET, sr.SENTENCES_SHEET, sr.REPORT_CONFLICTS_SHEET)),
    (GENERAL_BOOK_SHEET, "Загальні - назви підрозділу, групи Signal, підрозділи",
     "Налаштовується один раз. " + _ROWS_HINT, sb.TAB_GENERAL, (GENERAL_SHEET, SUBDIVISIONS_SHEET)),
)
# [(аркуш, таблиця), ...] - усі таблиці теперішнього вигляду книги.
BOOK_TABLES = tuple((sheet_name, table) for sheet_name, _title, _hint, _color, tables in BOOK_SHEETS for table in tables)
# [(аркуш, колишня назва таблиці), ...] (TABLE_ALIASES) - така смуга теж знайома
# програмі, а не невідома таблиця (sb.unknown_bands).
LEGACY_TABLES = tuple((PLACE[table], alias) for table, aliases in TABLE_ALIASES.items() for alias in aliases)


# Таблиці, яких у книзі може не бути: без них на аркуші "Розрахунок" нічого не
# позначено.
_ADDED_IN_PLACE = (CALCULATION_SUM_SHEET, CALCULATION_PEOPLE_SHEET)


def missing_book_tables(settings_path):
    """sb.missing_tables для BOOK_TABLES, але таблиця під колишньою назвою
    (TABLE_ALIASES) є. Не рахуються й таблиці _ADDED_IN_PLACE."""
    return [
        (sheet_name, table) for sheet_name, table in sb.missing_tables(settings_path, BOOK_TABLES)
        if table not in _ADDED_IN_PLACE
        and all(sb.missing_tables(settings_path, [(sheet_name, alias)]) for alias in TABLE_ALIASES.get(table, ()))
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
    ("Людину вже перевірено вручну - не показувати її на аркушах ручної перевірки", (_at(REVIEW_SHEET),)),
    ("Не показувати людину в mis_match.xlsx за певні дні (те саме робить «Ігнорувати» в самому mis_match.xlsx)",
     (_at(IGNORE_SHEET),)),
    ("Правило мінімуму людей на 30 не стосується людини", (_at(ON_30_EXCLUDED_SHEET),)),
    ("Людину підрозділ може не подавати у файлах БЧС", (_at(ABSENT_SHEET),)),
    ("Перейменувати статус, змінити його колір чи виплату, додати новий статус", (_at(STATUSES_SHEET),)),
    ("Що програма вважає відпусткою, статусом за замовчуванням, переведенням тощо", (_at(sr.GROUPS_SHEET),)),
    ("Що писати в ОБЛІК для виплат, коли підрозділ уточнює статус", (_at(OVERRIDES_SHEET), _at(PRIORITY_SHEET))),
    ("Програма не розпізнає новий заголовок чи речення рапорту", (_at(sr.HEADINGS_SHEET), _at(sr.SENTENCES_SHEET))),
    ("Правила звірки статусів з книгами addons", (_at(sr.ADDONS_SHEET), _at(sr.EQUIVALENT_SHEET), _at(sr.TRAINING_SHEET))),
    ("Вписати суму й людей, яких позначати на аркуші «Розрахунок»",
     (_at(CALCULATION_SUM_SHEET), _at(CALCULATION_PEOPLE_SHEET))),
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
        # Групи, яких у книзі немає (sr.GROUPS_ADDED_LATER: книга, записана до
        # їх появи), - стандартні.
        defaults = default_statuses.default_rule_data()["STATUS_GROUPS"]
        result["STATUS_GROUPS"] = {**groups, **{key: defaults[key] for key in sr.GROUPS_ADDED_LATER if key not in groups}}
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
        calculation, ticked = {}, []
        if sb.has_table(workbook, *_at(CALCULATION_SUM_SHEET)):
            calculation = sb.read_settings_sheet(workbook, CALCULATION_BOOK_SHEET, CALCULATION_SETTINGS,
                                                 section=CALCULATION_SUM_SHEET)
        if sb.has_table(workbook, *_at(CALCULATION_PEOPLE_SHEET)):
            ticked = _text_rows(sb.read_rows(workbook, CALCULATION_BOOK_SHEET, CALCULATION_COLUMNS,
                                             section=CALCULATION_PEOPLE_SHEET), "name")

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
    if calculation.get("CALCULATION_SUM"):
        data["CALCULATION_SUM"] = calculation["CALCULATION_SUM"]
    if ticked:
        data["CALCULATION_PEOPLE"] = ticked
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


def _calculation_sections(data):
    """Таблиці аркуша CALCULATION_BOOK_SHEET з даними data."""
    return [
        sb.Section(CALCULATION_SUM_SHEET, TABLE_HINTS[CALCULATION_SUM_SHEET], settings=CALCULATION_SETTINGS,
                   values={"CALCULATION_SUM": data.get("CALCULATION_SUM")}),
        sb.Section(CALCULATION_PEOPLE_SHEET, TABLE_HINTS[CALCULATION_PEOPLE_SHEET], CALCULATION_COLUMNS,
                   [{"name": name} for name in _as_list(data.get("CALCULATION_PEOPLE"))]),
    ]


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
    for section in _calculation_sections(data):
        sections[section.name] = section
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


# ------------------------------------------- "Ігнорувати" з mis_match.xlsx


def _day(text):
    try:
        return datetime.strptime(text, sb.DATE_FORMAT).date()
    except (TypeError, ValueError):
        return None


def _date_text(day):
    return day.strftime(sb.DATE_FORMAT)


def _range_text(start, end):
    return _date_text(start) if start == end else f"{_date_text(start)}-{_date_text(end)}"


def _new_ignore_periods(before, marks):
    """[(ключ звірки, ПІБ, початок, кінець)] позначок "ignore", яких ще немає
    в "Ігнорування розбіжностей" (before - read_settings): періоди однієї
    людини й звірки, що перетинаються чи межують, - одним."""
    wanted = {}
    for mark in marks:
        if mark.table != "ignore":
            continue
        person = sb.normalize_name(mark.name)
        covered = False
        for entry in before["IGNORE_LISTS"].get(mark.check, []):
            start_text, end_text = _period_bounds(entry["period"])
            start, end = _day(start_text), _day(end_text or start_text)
            if sb.normalize_name(entry["name"]) == person and start and end and start <= mark.start and mark.end <= end:
                covered = True
        if not covered:
            wanted.setdefault((mark.check, person), (mark.name, []))[1].append((mark.start, mark.end))
    periods = []
    for (key, _person), (name, ranges) in wanted.items():
        joined = []
        for start, end in sorted(ranges):
            if joined and start <= joined[-1][1] + timedelta(days=1):
                joined[-1][1] = max(joined[-1][1], end)
            else:
                joined.append([start, end])
        periods += [(key, name, start, end) for start, end in joined]
    return periods


def _new_review_pairs(before, marks):
    """[(ПІБ, "дд.мм.рррр")] позначок "review", яких ще немає в обох колонках
    "Без ручної перевірки"."""
    done = [{(entry["date"], sb.normalize_name(entry["name"])) for entry in before[key]}
            for key in ("EXCLUDE_FROM_REVIEW", "EXCLUDE_FROM_PAYMENTS_REVIEW")]
    pairs = {}
    for mark in marks:
        if mark.table == "review":
            key = (_date_text(mark.start), sb.normalize_name(mark.name))
            if not all(key in entries for entries in done):
                pairs.setdefault(key, (mark.name, key[0]))
    return list(pairs.values())


def _ignore_area(workbook, table, columns):
    area = sb.find_area(workbook, *_at(table), columns)
    if area is None:
        raise sb.SettingsError(f"{sb.SETTINGS_FILE_NAME}: немає таблиці «{table}» - «Ігнорувати» вписати нікуди.")
    return area


def _fill_table(area, rows):
    """Записує rows ([{key колонки: значення}]) у порожні рядки таблиці area;
    бракує їх - вставляє нові (з двома порожніми про запас)."""
    width = max(area.sheet.max_column, area.width)
    free = [row for row in area.rows()
            if all(sb.is_blank(area.sheet.cell(row=row, column=column).value) for column in range(1, width + 1))]
    if len(free) < len(rows):
        count = len(rows) - len(free) + 2
        first_new = area.last_row + 1
        sb.insert_rows(area, count)
        free += range(first_new, first_new + count)
    for row, values in zip(free, rows):
        sb.set_cells(area, row, values)


def _add_review_pairs(workbook, pairs):
    """Пара, що вже є в "Без ручної перевірки" лише з однією галочкою, дістає
    обидві; нова - новий рядок."""
    area = _ignore_area(workbook, REVIEW_SHEET, REVIEW_COLUMNS)
    new = []
    for name, date_text in pairs:
        row = next((row for row in area.rows()
                    if sb.normalize_name(area.text(row, "name")) == sb.normalize_name(name)
                    and area.text(row, "date") == date_text), None)
        if row is None:
            new.append({"name": name, "date": date_text, "review": True, "payments": True})
        else:
            sb.set_cells(area, row, {"review": True, "payments": True})
    _fill_table(area, new)


def _holds_marks(path, before, periods, pairs):
    """Чи записана книга path: усі інші налаштування ті самі, що й before, усі
    колишні винятки на місці, а нові - додані."""
    try:
        after = read_settings(path)
    except sb.SettingsError:
        return False
    changed = ("IGNORE_LISTS", "EXCLUDE_FROM_REVIEW", "EXCLUDE_FROM_PAYMENTS_REVIEW")
    if {key: value for key, value in after.items() if key not in changed} != \
            {key: value for key, value in before.items() if key not in changed}:
        return False
    kept = all(entry in after["IGNORE_LISTS"][key]
               for key, entries in before["IGNORE_LISTS"].items() for entry in entries)
    kept = kept and all(entry in after[key] for key in changed[1:] for entry in before[key])
    added = all(any(entry["period"] == _range_text(start, end) and sb.normalize_name(entry["name"]) == sb.normalize_name(name)
                    for entry in after["IGNORE_LISTS"][key])
                for key, name, start, end in periods)
    added = added and all(any(entry["date"] == date_text and sb.normalize_name(entry["name"]) == sb.normalize_name(name)
                              for entry in after[key])
                          for name, date_text in pairs for key in changed[1:])
    return kept and added


def add_ignore_marks(settings_path, marks):
    """Обране "Ігнорувати" в mis_match.xlsx (content/ignore_marks.Mark: table,
    check, name, start, end) - у книгу налаштувань: з аркушів звірок - в
    "Ігнорування розбіжностей", з аркушів ручної перевірки - у "Без ручної
    перевірки" (обидві колонки). Уже вписане не дублюється. Повертає, що додано,
    рядками для підсумку ([] - нічого нового). Книгу не вдалося записати -
    sb.SettingsError, книга лишається як була."""
    before = read_settings(settings_path)
    periods = _new_ignore_periods(before, marks)
    pairs = _new_review_pairs(before, marks)
    if not periods and not pairs:
        return []
    workbook = sb.load_editable(settings_path)
    labels = dict(BOOKS)
    if periods:
        _fill_table(_ignore_area(workbook, IGNORE_SHEET, IGNORE_COLUMNS), [
            {"name": name, "book": labels[key], "start": _date_text(start),
             "end": _date_text(end) if end != start else None}
            for key, name, start, end in periods
        ])
    if pairs:
        _add_review_pairs(workbook, pairs)
    _rewrite_instructions(workbook)
    if not sb.save_checked(workbook, settings_path, lambda path: _holds_marks(path, before, periods, pairs)):
        raise sb.SettingsError(f"«Ігнорувати» не вписано в {settings_path}: записана книга не пройшла перевірку й "
                               "лишилась без змін. Впишіть винятки в неї вручну.")
    added = [f"{name} - {labels[key]}, {_range_text(start, end)}" for key, name, start, end in periods]
    return added + [f"{name} - без ручної перевірки за {date_text}" for name, date_text in pairs]


def _upgrade_layout(settings_path, data):
    """Дані для constants.py. Книга теперішнього вигляду (таблиці зі смугами
    "■") - лише користувача: програма її не переписує й нічого в неї не
    дописує (рішення користувача 30.12.2026: статуси, кольори й тексти, які він
    змінив, такими й лишаються). Таблиці в книзі немає - замість неї стандартні
    значення, про що жовтий рядок; таблицю перейменовано - зупинка з
    поясненням (sb.stop_if_renamed).

    Переписується лише книга колишнього вигляду (кожна таблиця - на власному
    аркуші, без смуг) - один раз, у теперішній: ті самі дані, відсутні таблиці
    статусів - стандартні. Копія колишньої книги лишається поруч ("... (до
    оновлення).xlsx"); якщо переписана книга, прочитана назад, у чомусь не
    збіглася - колишня повертається на місце. Книга відкрита в Excel - спроба
    при наступному запуску."""
    upgraded = _with_equivalent_notes(with_default_statuses(data))
    missing = missing_book_tables(settings_path)
    if not missing:
        return upgraded
    if sb.has_bands(settings_path):
        sb.stop_if_renamed(settings_path, missing, sb.unknown_bands(settings_path, BOOK_TABLES + LEGACY_TABLES))
        names = ", ".join(f"«{table}»" for _sheet_name, table in missing)
        print_yellow(f"{settings_path}: немає таблиць {names} - замість них беруться стандартні значення.")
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

