import re
from datetime import datetime, timedelta
from functools import lru_cache

import pandas as pd

from constants import (
    NUMBER_OF_DOCUMENTS_BRS_EVERY_WEEK,
    NUMBER_OF_DOCUMENTS_BRS_EVERY_DAY,
    SHORT_UNIT_BATTALION,
    SHORT_UNIT_BRIGADE,
    MONEY_REPORT_CATEGORIES,
    HIGHER_COMMANDER_TITLE,
    NOT_PAID_IGNORED_WHEN_CONFIRMED_BY,
    SUBDIVISION_REPORT_CATEGORIES,
)
from utils.column_names import canonical_column_name, column_names_of
from content.br_flags import always_in_br
from utils.project_settings import section_key
from utils.date_utils import to_date, date_to_str
from utils.logging_utils import print_yellow

MONTH_NAMES_NOMINATIVE_UPPER = {
    1: "СІЧЕНЬ", 2: "ЛЮТИЙ", 3: "БЕРЕЗЕНЬ", 4: "КВІТЕНЬ", 5: "ТРАВЕНЬ", 6: "ЧЕРВЕНЬ",
    7: "ЛИПЕНЬ", 8: "СЕРПЕНЬ", 9: "ВЕРЕСЕНЬ", 10: "ЖОВТЕНЬ", 11: "ЛИСТОПАД", 12: "ГРУДЕНЬ",
}

MONTH_NAMES_GENITIVE_LOWER = {
    1: "січня", 2: "лютого", 3: "березня", 4: "квітня", 5: "травня", 6: "червня",
    7: "липня", 8: "серпня", 9: "вересня", 10: "жовтня", 11: "листопада", 12: "грудня",
}


def month_nominative_upper(month_int):
    return MONTH_NAMES_NOMINATIVE_UPPER[month_int]


def month_genitive_lower(month_int):
    return MONTH_NAMES_GENITIVE_LOWER[month_int]


def _clean_pib_spacing(name):
    """Виправляє розрив апострофа (В' Ярош -> В'Ярош) і зайві пробіли в ПІБ - спільний
    перший крок normalize_name (тут) і content.br_helpers.convert_to_short_name (де
    далі йде ще й розбиття на прізвище/ім'я/по батькові, чого тут не потрібно)."""
    cleaned = re.sub(r"(В|в)'[\s]+([а-яА-ЯІіЇїЄєҐґ])", r"\1'\2", name.strip())
    return " ".join(cleaned.split())


def normalize_name(name):
    """Нормалізує ПІБ для зіставлення в межах ОБЛІК.xlsx (пробіли, апостроф, регістр)."""
    if not isinstance(name, str):
        return ""
    return _clean_pib_spacing(name).upper()


@lru_cache(maxsize=None)
def _category_names(category_name):
    return frozenset(alt.strip().upper() for alt in category_name.split("|"))


def _category_name_matches(category_name, normalized_value):
    """Чи збігається normalized_value (ВЖЕ у ВЕРХНЬОМУ регістрі, обрізаний) з
    назвою категорії category_name. Назва категорії може містити КІЛЬКА варіантів
    написання, розділених "|" (напр. "Задув.|задув|задут" - одна категорія, кілька
    написань того самого слова, які реально трапляються в ОБЛІК.xlsx, замість
    окремої категорії на кожен варіант) - збіг з БУДЬ-ЯКИМ із варіантів рахується
    як збіг із самою категорією. Назва без "|" - звичайне порівняння, як і раніше."""
    return normalized_value in _category_names(category_name)


# Статуси, які тут - одна категорія виплати (рішення користувача):
# generator_timesheet пише зниклих безвісти, полонених та інтернованих окремо -
# "БЗ", "полон", "Інт", - а колись писав спільне "100_БЗ" (воно лишилось у
# старих ОБЛІК.xlsx). Категорія для будь-якого з них шукається для кожного з
# цих написань у цьому порядку, тож усі вони потрапляють у ту саму категорію -
# першу, що знає котрийсь із них (у книзі налаштувань - "безвісті|...|БЗ|100_БЗ"
# пункту "100_СПЕЦКОНТИНГЕНТ").
SPETSKONTYNGENT_STATUSES = ("БЗ", "полон", "Інт", "100_БЗ")
_SPETSKONTYNGENT_NORMALIZED = tuple(status.upper() for status in SPETSKONTYNGENT_STATUSES)


# Арешт: generator_timesheet пише його кодом "Аршт" (аркуш «Статуси» його
# книги), а категорія пункту "NOT_PAID" книги налаштувань - "Арешт|арешт|...".
# Без цього "Аршт" з ОБЛІК рапорт не впізнавав: дні мовчки не оплачувались, а
# людини не було в "Не виплачувати" (звірка з наказом 260, 22.12.2026).
_STATUS_ALIASES = {"АРШТ": ("АРШТ", "АРЕШТ")}


def _category_lookup_values(normalized_value):
    """Написання (ВЖЕ у ВЕРХНЬОМУ регістрі), під якими шукати категорію для
    normalized_value: для статусу з SPETSKONTYNGENT_STATUSES - усі вони (одна
    категорія на всіх), для "Аршт" - ще й "Арешт" (_STATUS_ALIASES), інакше -
    лише воно саме."""
    if normalized_value in _SPETSKONTYNGENT_NORMALIZED:
        return _SPETSKONTYNGENT_NORMALIZED
    return _STATUS_ALIASES.get(normalized_value, (normalized_value,))


def resolve_status_category(raw_status, pidrozdil=None, categories=None):
    """Повертає назву категорії (ключ у constants.MONEY_REPORT_CATEGORIES[30 чи 100],
    напр. "МЕДИК"/"РТГр"/"БД(СЗ)"/"ЗВРез") для сирого значення колонки СТАТУС, або
    None, якщо жодна категорія не відповідає. Категорії тут НЕ дублюються окремими
    константами - назва є лише один раз, у самому MONEY_REPORT_CATEGORIES.

    categories - те саме джерело категорій, що й в resolve_category_config/
    resolve_reportable_categories (за замовчуванням - constants.MONEY_REPORT_CATEGORIES;
    звіт на командира/ТВО передає constants.COMMANDER_MONEY_REPORT_CATEGORIES). Раніше
    завжди звірялось лише з глобальним MONEY_REPORT_CATEGORIES, незалежно від того, який
    саме набір категорій передав викликач build_category_rows - категорія, що існує лише
    в COMMANDER_MONEY_REPORT_CATEGORIES (чи в переданому тестом власному наборі), просто
    ніколи не розпізнавалась.

    Порівняння - БЕЗ урахування регістру (значення статусу завжди звіряється у
    ВЕРХНЬОМУ регістрі, щоб "ртгр"/"Ртгр"/"РТГр" з файлу вважались однаковим
    статусом), тож порівнювати напряму з такими ключами, як "РТГр"/"ЗВРез" (де є
    рядкові літери), звичайним "==" не можна - вони ніколи не збіглися б (див.
    _category_name_matches - також підтримує кілька варіантів написання через "|").
    Повертається КАНОНІЧНЕ написання ключа з MONEY_REPORT_CATEGORIES (цілий ключ,
    разом з усіма "|"-варіантами, якщо їх кілька), а не те, як його ввели у файлі.
    "БЗ"/"полон"/"Інт" - одна категорія (SPETSKONTYNGENT_STATUSES).

    Підрозділ з "Категорією в рапорті" (таблиця "Підрозділи" книги налаштувань,
    напр. МЕДИК) дає цю категорію незалежно від статусу."""
    subdivision_category = SUBDIVISION_REPORT_CATEGORIES.get(section_key(pidrozdil or ""))
    if subdivision_category:
        return subdivision_category

    normalized_status = str(raw_status or "").strip().upper()
    if not normalized_status:
        return None

    if categories is None:
        categories = MONEY_REPORT_CATEGORIES

    for value in _category_lookup_values(normalized_status):
        for point_categories in categories.values():
            for category_name, config in point_categories.items():
                if category_name == "general" or not isinstance(config, dict):
                    continue
                if _category_name_matches(category_name, value):
                    return category_name

    return None


def get_tvo_commander_periods(rows_with_tvo_data, position_title, period_start, period_end):
    """Повертає список {"pib", "start", "end"} для КОЖНОГО рядка ТВО (книга налаштувань,
    таблиця "Хто ознайомлюється" - content/officials.tvo_rows), де хтось значиться ТВО на посаду position_title (типово - HIGHER_COMMANDER_TITLE) з
    періодом дії (Start/End), що перетинається з [period_start; period_end] - "start"/"end"
    кожного запису вже обрізані до меж цього перетину (date, не datetime).

    generate_report_for_commander_money.py використовує САМЕ періоди (а не лише ПІБ) -
    кожен ТВО має рахуватись лише за дні своєї фактичної заміни, а не за весь місяць."""
    period_start = to_date(period_start)
    period_end = to_date(period_end)

    periods = []
    for row in rows_with_tvo_data:
        if row.get("ПОСАДА") != position_title or not row.get("ТВО"):
            continue
        try:
            row_start = to_date(row["Start"])
            row_end = to_date(row["End"])
        except (KeyError, ValueError):
            continue
        if row_start <= period_end and row_end >= period_start:
            periods.append({
                "pib": normalize_name(row.get("ПІБ", "")),
                "start": max(row_start, period_start),
                "end": min(row_end, period_end),
            })
    return periods


def get_tvo_commander_pibs(rows_with_tvo_data, position_title, period_start, period_end):
    """Повертає нормалізовані ПІБ усіх, хто в рядках ТВО (content/officials.tvo_rows) значиться ТВО на
    посаду position_title (типово - HIGHER_COMMANDER_TITLE) з періодом дії (Start/End), що
    перетинається з [period_start; period_end]. Такі люди НЕ потрапляють у жоден пункт
    ГОЛОВНОГО рапорту на додаткову винагороду - для тимчасово виконуючих обов'язки
    командира є окремий рапорт (generators/generate_report_for_commander_money.py)."""
    return {
        period["pib"]
        for period in get_tvo_commander_periods(rows_with_tvo_data, position_title, period_start, period_end)
    }


# Якщо ХОЧ В ОДНІЙ комірці дати (не в колонці СТАТУС!) за місяць стоїть одне з
# цих значень - людина взагалі не потрапляє в рапорт, незалежно від значень у
# решти її комірок дат. "СЗЧ" тут свідомо НЕМАЄ - це звичайна названа категорія
# пункту "NOT_PAID" (MONEY_REPORT_CATEGORIES), рахується за конкретний день, а
# не виключає людину з рапорту цілком (див. _exclude_by_excluded_day_value нижче).
# За прямою вказівкою користувача "ПРВД" замінено двома статусами: "ПРВДБ" -
# переведений у підрозділи бригади (виплату здійснює підрозділ, куди переведено -
# у рапорт НЕ потрапляє), "ПРВДВЧ" - переведений в іншу військову частину
# (виплату здійснюємо ми - ПОТРАПЛЯЄ в рапорт, тож його тут НЕМАЄ: дні ПРВДВЧ, як
# і інші коди без категорії, просто не оплачуються, решта днів - як завжди).
# Колишній "ПРВД" лишається тут, поки ще трапляється у вже заповненому ОБЛІК -
# інакше такі люди раптом потрапили б у рапорт.
EXCLUDED_DAY_VALUES = {"ПРВДБ", "ПРВД"}


def _row_has_excluded_day_value(row, date_columns):
    """Чи є хоч ОДИН день у місяці, де сама комірка ОБЛІК.xlsx (не СТАТУС людини,
    а значення в колонці конкретної дати) дорівнює одному зі значень
    EXCLUDED_DAY_VALUES ("ПРВДБ", колишній "ПРВД") - незалежно від регістру."""
    for col in date_columns:
        raw_value = row.get(col)
        if raw_value is None or raw_value == "" or pd.isna(raw_value):
            continue
        if str(raw_value).strip().upper() in EXCLUDED_DAY_VALUES:
            return True
    return False


def record_exclusion(exclusions, row, reason, point="", period="", status=""):
    """Додає запис про ОДНУ подію виключення (не людину - та сама людина може
    отримати КІЛЬКА записів, по одному на кожну причину/пункт) у exclusions -
    окремий .xlsx "хто не потрапив у рапорт - причина" (підтверджено
    користувачем: "Усі виключення (і повні, і часткові по пунктах)", "вказуй у
    одному файлі людей та періоди які не попали в рапорт", "добав колонку
    статуси") - _write_excluded_people_log (generators/generate_report_for_get_money.py)
    наприкінці генерації рапорту. status - сам текст комірки(ок) ОБЛІК.xlsx
    (напр. "ПРВДБ"/"СЗЧ"/"Навч"), окремо від "ПРИЧИНА" (готове речення для
    читання людиною) - де відомий; "" - де виключення не прив'язане до
    конкретного текстового статусу (напр. командир/ТВО, відсутня підстава).
    Жодної дії, якщо exclusions - None (виклики без потреби в логуванні
    лишаються без змін)."""
    if exclusions is None:
        return
    exclusions.append({
        "ПІДРОЗДІЛ": row.get("ПІДРОЗДІЛ", ""), "ПОСАДА": row.get("ПОСАДА", ""),
        "ЗВАННЯ": row.get("ЗВАННЯ", ""), "ПІБ": row.get("ПІБ", ""),
        "ПУНКТ": point, "ПЕРІОД": period, "СТАТУС": status, "ПРИЧИНА": reason,
    })


def _format_period(date_columns):
    """"01.07.2026-31.07.2026" з непорожнього списку колонок-дат (відсортованих
    чи ні - бере МІН/МАКС, не перший/останній елемент), інакше ""."""
    if not date_columns:
        return ""
    return f"{min(date_columns):%d.%m.%Y}-{max(date_columns):%d.%m.%Y}"


def _matched_excluded_day_value(row, date_columns):
    """Перше (за порядком date_columns) значення комірки row, що буквально
    збігається з одним із EXCLUDED_DAY_VALUES - для колонки "СТАТУС" логу
    виключень (record_exclusion); "" - якщо такого дня немає."""
    for col in date_columns:
        raw_value = row.get(col)
        if raw_value is None or raw_value == "" or pd.isna(raw_value):
            continue
        text = str(raw_value).strip().upper()
        if text in EXCLUDED_DAY_VALUES:
            return text
    return ""


def _exclude_by_excluded_day_value(rows_with_data, date_columns, exclusions=None):
    """Прибирає з рапорту в/сл, у кого ХОЧ ЗА ОДИН день місяця в комірці
    ОБЛІК.xlsx стоїть "ПРВДБ" (переведений у підрозділи бригади - виплату
    здійснює той підрозділ; колишній "ПРВД" - так само) - людина взагалі не
    потрапляє в рапорт (не лише за
    ЦЕЙ конкретний день), незалежно від того, які значення стоять у решти її
    комірок дат (навіть якщо там, наприклад, 100 чи 30 за інші дні). "СЗЧ" сюди
    НЕ входить - це звичайна названа категорія пункту "NOT_PAID"
    (constants.MONEY_REPORT_CATEGORIES) і рахується day-by-day, як і решта
    категорій: сам день СЗЧ потрапляє в пункт "Не виплачувати...", а ІНШІ дні
    місяця людини й далі рахуються за своїми категоріями як завжди - на відміну
    від "ПРВДБ", що виключає людину з рапорту ЦІЛКОМ. "ПРВДВЧ" (в іншу в/ч -
    виплату здійснюємо ми) теж НЕ виключає. "СЗЧ, що почався ЦЬОГО місяця" - окреме правило,
    _exclude_by_szch_started_this_month нижче.

    exclusions - money_report_helpers.record_exclusion, опційний збір для
    окремого .xlsx "хто не потрапив у рапорт - причина"."""
    kept, removed = [], []
    for row in rows_with_data:
        (removed if _row_has_excluded_day_value(row, date_columns) else kept).append(row)
    for row in removed:
        record_exclusion(
            exclusions, row, "ПРВДБ - переведений у підрозділи бригади, виплату здійснює інший підрозділ",
            period=_format_period(date_columns), status=_matched_excluded_day_value(row, date_columns),
        )
    return kept


_TRANSFERRED_TO_OTHER_UNIT_VALUE = "ПРВДВЧ"


def _blank_days_from_first_prvdvch(rows_with_data, date_columns):
    """Людина, переведена в ІНШУ військову частину ("ПРВДВЧ" - виплату далі
    здійснюємо МИ, тож вона й лишається в рапорті, на відміну від "ПРВДБ" у
    _exclude_by_excluded_day_value вище) - потрапляє в рапорт ЛИШЕ за дні ДО
    моменту появи цього статусу (підтверджено користувачем: "включаємо до
    рапорту тільки ті періоди до моменту появи статусу ПРВДВЧ") - усі дні
    ПІСЛЯ першого хронологічного дня з буквальним "ПРВДВЧ" порожняться (до
    None), незалежно від того, що в них насправді записано - навіть якщо там
    лишилось старе число 30/100/170 (людину вже перевели, тож "забутий"
    старий код не повинен випадково повернути їй оплату за ці дні). Сам
    ПЕРШИЙ день із "ПРВДВЧ" НЕ порожниться (лишається буквальним "ПРВДВЧ") -
    він однаково НЕ належить жодній категорії MONEY_REPORT_CATEGORIES (як і
    решта кодів відпустки/відрядження), тож на сам рапорт це не впливає.

    Якщо "ПРВДВЧ" за місяць немає взагалі - рядок лишається повністю
    незмінним (найчастіший випадок)."""
    result = []
    for row in rows_with_data:
        first_index = None
        for index, col in enumerate(date_columns):
            raw_value = row.get(col)
            if raw_value is None or raw_value == "" or pd.isna(raw_value):
                continue
            if str(raw_value).strip().upper() == _TRANSFERRED_TO_OTHER_UNIT_VALUE:
                first_index = index
                break

        if first_index is None:
            result.append(row)
            continue

        patched = dict(row)
        for col in date_columns[first_index + 1:]:
            patched[col] = None
        result.append(patched)
    return result


# Нюанс, підтверджений користувачем: людина, чий СЗЧ триває з ПОПЕРЕДНЬОГО
# місяця (перенесено - див. _row_started_szch_this_month) і "повернулась" цього
# місяця, ВСЕ ОДНО НЕ отримує виплату, якщо статус, у який вона повернулась -
# САМЕ "ЗВРез" (порівнюється з СИРИМ текстом комірки, а не через
# resolve_status_category/MONEY_REPORT_CATEGORIES - "ЗВРез" наразі НЕ
# зареєстрована як категорія MONEY_REPORT_CATEGORIES, тож звичайне визначення
# категорії дня повернуло б None; це правило має спрацьовувати незалежно від
# того, чи (і коли) користувач сам додасть "ЗВРез" туди).
_SZCH_RETURN_EXCLUDED_VALUES = {"ЗВРЕЗ"}

# Пункт "NOT_PAID" (constants.MONEY_REPORT_CATEGORIES) - ОКРЕМА, динамічно названа
# категорія для КОЖНОГО свого "непрацездатного" статусу (зараз "СЗЧ" і
# "Задув.|задув|задут", у майбутньому можливі ще) - "почався цього місяця"
# нижче ТЕЖ має реагувати на БУДЬ-ЯКИЙ з них однаково, а не лише на буквальне
# "СЗЧ" (підтверджено користувачем на реальному прикладі: "Задув." - такий
# самий "зіпсований місяць", як і "СЗЧ" - не оплачується ЖОДЕН звичайний
# пункт, незалежно від того, якими були дні ДО початку "Задув."/"СЗЧ").
_NOT_PAID_POINT = "NOT_PAID"


def _is_not_paid_value(raw_value):
    """Чи сире значення комірки ОБЛІК.xlsx - буквально назва котроїсь НАЗВАНОЇ
    категорії пункту "NOT_PAID" (resolve_day_value_and_category/
    _resolve_category_point_and_name - регістронезалежно, з підтримкою
    кількох написань через "|", як-от "Задув.|задув|задут"). Не рядок (число
    30/100/70/170/10 чи None) - завжди False: самі лише ЦИФРИ дня НІКОЛИ не є
    NOT_PAID-категорією."""
    if not isinstance(raw_value, str):
        return False
    point, _category_name = _resolve_category_point_and_name(raw_value)
    return point == _NOT_PAID_POINT


def _target_month_date_columns(date_columns):
    """Підмножина date_columns, що належить ОСНОВНОМУ місяцю генерації (місяць/рік
    ОСТАННЬОЇ колонки - сам місяць генерації завжди йде аж до свого останнього
    дня, тоді як "перенесений" день, якщо є, лише ОДИН і завжди ПЕРШИЙ).

    РЕГРЕСІЯ (реальний випадок, підтверджено користувачем): реальний ОБЛІК.xlsx
    тримає date_columns[0] як довідковий день з ОСТАННЬОГО дня ПОПЕРЕДНЬОГО
    місяця (той самий принцип, що й NUMBER_OF_DOCUMENTS_BRS_EVERY_DAY у
    constants.py) - цю клітинку часто НЕ заповнюють, навіть якщо людина вже
    була СЗЧ/NOT_PAID і раніше. Без цього фільтра порожня клітинка цього
    довідкового дня хибно читалась як "є день без СЗЧ перед СЗЧ" - людина, чий
    СЗЧ насправді триває з ПОПЕРЕДНЬОГО місяця (ніякого правопорушення САМЕ
    цього місяця), помилково вважалась "почала СЗЧ цього місяця" (_row_started_
    szch_this_month) і потрапляла в "NOT_PAID" з попередженням, хоча мала би
    ігноруватись цілком (_row_szch_whole_month), як і решта по-справжньому
    "цілий місяць СЗЧ" випадків."""
    if not date_columns:
        return []
    target_month, target_year = date_columns[-1].month, date_columns[-1].year
    return [col for col in date_columns if col.month == target_month and col.year == target_year]


def _row_started_szch_this_month(row, date_columns):
    """Визначає, чи людина "скоїла злочин ЦЬОГО місяця" (пішла в СЗЧ, стала
    "Задув." чи іншу категорію пункту "NOT_PAID" ПРОТЯГОМ поточного місяця,
    _is_not_paid_value вище) - підтверджено користувачем, на прикладах
    (нижче - "СЗЧ" для стислості, але так само працює для "Задув."/будь-якої
    іншої категорії "NOT_PAID", і для ЗМІШАНИХ випадків - напр. спершу "СЗЧ",
    потім того самого місяця "Задув." - теж "почався цього місяця"):

    1. 01-10 - будь-який статус (НЕ СЗЧ), 11 - СЗЧ (без повернення до кінця
       місяця) -> True (виключити).
    2. 01-10 - будь-який статус, 11 - СЗЧ, 17 - повернення (будь-який звичайний
       статус) -> ВСЕ ОДНО True (виключити) - раз СЗЧ ПОЧАВСЯ цього місяця,
       подальше повернення в ТОМУ Ж місяці нічого не змінює: "скоїв злочин
       цього місяця" - місяць уже "зіпсований" цілком.
    3. 01-10 - СЗЧ (з ПОПЕРЕДНЬОГО місяця - перший день місяця ВЖЕ був СЗЧ),
       11 - звичайний статус (10/30/100/70/170) -> False (НЕ виключати) - це
       "повернення", а не "втеча цього місяця".

    Тобто вирішує НЕ сам факт наявності "СЗЧ" десь у місяці, а те, чи ПЕРШИЙ
    КАЛЕНДАРНИЙ день місяця (date_columns[0] - буквально, а НЕ перший
    НЕПОРОЖНІЙ день, як було раніше) вже був "СЗЧ" - якщо так, СЗЧ перенесено
    з попереднього місяця (можливе повернення); якщо ні (перший день - будь-що
    ІНШЕ, включно з порожньою коміркою), а "СЗЧ" з'явився ПІЗНІШЕ - це відхід
    САМЕ цього місяця.

    РЕГРЕСІЯ (виявлено користувачем на реальному прикладі): раніше тут
    перевірявся ПЕРШИЙ НЕПОРОЖНІЙ день (порожні комірки просто пропускались) -
    для людини, чиї комірки ПОРОЖНІ на початку місяця,
    а "СЗЧ" з'являється ПІЗНІШЕ (напр. з 03-го числа, комірки 1-2-го - зовсім
    без значення, а не "звичайний статус"), це помилково читалось як "перший
    ДЕНЬ уже був СЗЧ" (сценарій 3 - перенесено з попереднього місяця), хоча
    порожня комірка НЕ доводить жодного статусу "до" СЗЧ - людина просто
    мовчки НЕ потрапляла під це правило (мала б, як і решта прикладів 1/2), і
    надалі, всупереч решті таких самих випадків, отримувала звичайну обробку
    "по днях".

    Нюанс "ЗВРез" (_SZCH_RETURN_EXCLUDED_VALUES) перевіряється тут же: у
    сценарії 3 (перший ДЕНЬ - буквально СЗЧ) - якщо ПЕРШИЙ день ПІСЛЯ
    СЗЧ-періоду (перший НЕ-СЗЧ день серед непорожніх) - "ЗВРез", повернення
    однаково НЕ рахується (виключити, True), навіть попри те, що це технічно
    не "втеча цього місяця" - "нюанс", підтверджений користувачем окремо від
    основного правила.

    "ПЕРШИЙ КАЛЕНДАРНИЙ день" тут - ПЕРШИЙ день ЦІЛЬОВОГО місяця генерації
    (_target_month_date_columns вище), а НЕ буквально date_columns[0] - якщо
    date_columns[0] - "перенесений" довідковий день з ПОПЕРЕДНЬОГО місяця
    (реальна структура ОБЛІК.xlsx), він сюди не враховується (інакше його
    часто-порожня клітинка хибно читалась би як "є день без СЗЧ перед СЗЧ")."""
    target_columns = _target_month_date_columns(date_columns)
    if not target_columns:
        return False

    values_in_order = []
    for col in target_columns:
        raw_value = row.get(col)
        if raw_value is None or raw_value == "" or pd.isna(raw_value):
            continue
        values_in_order.append(str(raw_value).strip().upper())

    if not values_in_order:
        return False

    first_day_raw_value = row.get(target_columns[0])
    first_day_is_not_paid = (
        first_day_raw_value is not None and first_day_raw_value != "" and not pd.isna(first_day_raw_value)
        and _is_not_paid_value(first_day_raw_value)
    )

    if first_day_is_not_paid:
        first_value_after = next((v for v in values_in_order if not _is_not_paid_value(v)), None)
        return first_value_after in _SZCH_RETURN_EXCLUDED_VALUES

    return any(_is_not_paid_value(v) for v in values_in_order)


def _exclude_by_szch_started_this_month(rows_with_data, date_columns):
    """Прибирає з БР документів (process_generate_br.py - людину, що пішла в
    СЗЧ ЦЬОГО місяця, не можна залучати до бойових розпоряджень) в/сл, хто
    пішов у СЗЧ ПРОТЯГОМ поточного місяця (_row_started_szch_this_month) -
    людина взагалі не потрапляє в БР за цей місяць, незалежно від решти її
    днів (навіть якщо вона встигла повернутись до звичайного статусу до кінця
    місяця) - підтверджено користувачем: "якщо за поточний місяць він скоїв
    злочин [пішов в СЗЧ] то він не отримує кошти, а якщо повернувся з СЗЧ
    [СЗЧ триває з попереднього місяця] тоді отримує кошти" (з нюансом ЗВРез).

    Рапорт на додаткову винагороду (generate_report_for_get_money.py/
    generate_report_for_commander_money.py) БІЛЬШЕ не використовує цю функцію
    (раніше - через user_input.py, СПІЛЬНУ точку для обох генераторів) - там
    "не отримує кошти" ТЕПЕР означає лише виключення зі ЗВИЧАЙНИХ пунктів
    (30/70/100/170/10), а не зникнення людини з рапорту ЦІЛКОМ: сам пункт
    "NOT_PAID" ("Не виплачувати...") існує САМЕ для документування, кому не
    платять - людина мала й далі з'являтись ТАМ за свої дні СЗЧ, а не ставати
    невидимою навіть у переліку тих, кому не платять - підтверджено
    користувачем на реальному прикладі (людина з десятками днів СЗЧ, що
    почався цього місяця, взагалі не з'являлась у рапорті). Див.
    _blank_non_szch_days_for_szch_started_this_month нижче - саме вона тепер
    виконує цю роль для рапорту на додаткову винагороду.

    Людина зі списку "Завжди в БР" книги налаштувань (content/br_flags.py) не
    прибирається: вона буває на позиціях і в статусі невиплати (напр. Задув),
    тож у БР має бути (рішення користувача)."""
    return [
        row for row in rows_with_data
        if always_in_br(row) or not _row_started_szch_this_month(row, date_columns)
    ]


def _row_szch_whole_month(row, date_columns):
    """Людина, у кого КОЖЕН день ЦІЛЬОВОГО місяця генерації (_target_month_date_columns -
    без "перенесеного" довідкового дня з попереднього місяця, якщо він є) -
    будь-яка категорія пункту "NOT_PAID" (СЗЧ/Задув./..., _is_not_paid_value;
    без жодної порожньої комірки чи ІНШОГО статусу) - підтверджено користувачем:
    така людина вже була в NOT_PAID-статусі ДО початку цільового місяця (увесь
    він - той самий статус, тобто перенесено з попереднього місяця - той самий
    принцип, що й у _row_started_szch_this_month), і протягом місяця не
    повертається - ЦЕ НЕ "правопорушення цього місяця". Її "не виплачувати" вже
    задокументовано раніше, тож до рапорту ЦЬОГО місяця вона не додається
    взагалі - ні рядком у "NOT_PAID", ні з попередженням про відсутню підставу
    для не виплати.

    РЕГРЕСІЯ (реальний випадок, підтверджено користувачем): людина пішла в СЗЧ
    ПОПЕРЕДНЬОГО місяця і лишається в СЗЧ УВЕСЬ цільовий місяць - без фільтра
    на "перенесений" довідковий день (чия клітинка часто лишається порожньою)
    ця функція раніше повертала False на першій (порожній) клітинці, і людина
    хибно вважалась "почала СЗЧ цього місяця" (_row_started_szch_this_month) -
    з'являлась у "NOT_PAID" з попередженням, хоча ніякого правопорушення САМЕ
    цього місяця не було."""
    target_columns = _target_month_date_columns(date_columns)
    if not target_columns:
        return False
    for col in target_columns:
        raw_value = row.get(col)
        if raw_value is None or raw_value == "" or pd.isna(raw_value):
            return False
        if not _is_not_paid_value(str(raw_value).strip().upper()):
            return False
    return True


def _exclude_szch_whole_month(rows_with_data, date_columns, exclusions=None):
    """Прибирає з рапорту людей, у кого NOT_PAID-статус триває ВЕСЬ цільовий
    місяць (_row_szch_whole_month) - ЦІЛКОМ (див. її docstring). NOT_PAID, що
    почався ЦЬОГО (цільового) місяця, сюди не потрапляє - він і далі рахується
    за своїми днями у "NOT_PAID".

    exclusions - money_report_helpers.record_exclusion, опційний збір для
    окремого .xlsx "хто не потрапив у рапорт - причина"."""
    kept, removed = [], []
    for row in rows_with_data:
        (removed if _row_szch_whole_month(row, date_columns) else kept).append(row)
    target_columns = _target_month_date_columns(date_columns)
    period = _format_period(target_columns)
    for row in removed:
        status_text = str(row.get(target_columns[0], "")).strip() if target_columns else "NOT_PAID"
        record_exclusion(exclusions, row, f"{status_text} триває весь місяць - вже задокументовано раніше", period=period, status=status_text)
    return kept


# Статуси, чия присутність УВЕСЬ цільовий місяць (_target_month_date_columns)
# ТЕЖ пишеться в exclusions (record_exclusion, ТОЙ САМИЙ .xlsx "хто не
# потрапив у рапорт", а не окремий файл - підтверджено користувачем: "чому 2
# файла це можна в 1"; row_month_long_status_exclusions нижче сама пропускає
# людей, уже записаних туди з ІНШОЇ причини, щоб та сама подія не дублювалась
# двічі) - саме ці 4 категорії (СЗЧ/переведення/загибель), незалежно від того,
# потрапила людина в сам рапорт на додаткову винагороду чи ні.
MONTH_LONG_STATUSES = ("СЗЧ", "ПРВДБ", "ПРВДВЧ", "ЗАГИБ", "ЗАГИБ.", "СМЕРТЬ")


def row_month_long_status(row, date_columns, statuses=MONTH_LONG_STATUSES):
    """(True, {зустрінуті статуси}) - якщо КОЖЕН день цільового місяця рядка
    (_target_month_date_columns) - один зі statuses (регістр байдужий); статус
    може бути неоднорідним (напр. ПРВДБ потім ПРВДВЧ) - будь-яка комбінація зі
    statuses підходить, і в результат ідуть УСІ зустрінуті значення. Інакше
    (хоч один день - порожній чи поза statuses) - (False, set())."""
    target_columns = _target_month_date_columns(date_columns)
    if not target_columns:
        return False, set()
    seen = set()
    for col in target_columns:
        raw_value = row.get(col)
        if raw_value is None or raw_value == "" or pd.isna(raw_value):
            return False, set()
        text = str(raw_value).strip().upper()
        if text not in statuses:
            return False, set()
        seen.add(text)
    return True, seen


def record_month_long_status_exclusions(rows_with_data, date_columns, exclusions):
    """Додає в exclusions (ТОЙ САМИЙ .xlsx "хто не потрапив у рапорт", а НЕ
    окремий файл - підтверджено користувачем) по одному запису на кожну
    людину, у кого ВЕСЬ цільовий місяць - один зі статусів MONTH_LONG_STATUSES
    (row_month_long_status). Людина, що вже МАЄ хоч один запис в exclusions
    (з будь-якої ІНШОЇ причини - напр. ту саму людину вже внесено як "ПРВДБ" з
    _exclude_by_excluded_day_value чи "триває весь місяць" з
    _exclude_szch_whole_month) - ПРОПУСКАЄТЬСЯ: та сама подія вже
    задокументована, повторювати її другим рядком не треба (підтверджено
    користувачем: "тим паче подія повторюється"). Жодної дії, якщо exclusions
    - None."""
    if exclusions is None:
        return
    already_recorded = {normalize_name(item["ПІБ"]) for item in exclusions}
    target_columns = _target_month_date_columns(date_columns)
    period = _format_period(target_columns)
    for row in rows_with_data:
        normalized_pib = normalize_name(row.get("ПІБ", ""))
        if normalized_pib in already_recorded:
            continue
        is_month_long, seen_statuses = row_month_long_status(row, date_columns)
        if not is_month_long:
            continue
        already_recorded.add(normalized_pib)
        status_text = ", ".join(sorted(seen_statuses))
        record_exclusion(exclusions, row, f"{status_text} - триває весь місяць", period=period, status=status_text)


def _cell_upper(raw_value):
    """Текст комірки ОБЛІК.xlsx у верхньому регістрі, без пробілів по краях;
    порожня комірка - ""."""
    if raw_value is None or raw_value == "" or pd.isna(raw_value):
        return ""
    return str(raw_value).strip().upper()


def with_reference_day(date_columns):
    """date_columns разом з довідковим днем - останнім днем попереднього місяця.
    Його значення є в рядках (user_input.py: read_datafile, reference_day), а
    серед днів рапорту його немає: рапорт за нього не складається, він лише
    показує, з чим людина увійшла в місяць. Правила, яким він потрібен:
    _blank_non_szch_days_for_szch_started_this_month (повернення з СЗЧ 1-го
    числа, поранення 1-го числа) і warn_zaduv_only_in_previous_month."""
    first = date_columns[-1].replace(day=1)
    return [first - timedelta(days=1), *(col for col in date_columns if col >= first)]


def _reference_day_value(row, date_columns, target_columns):
    """Значення довідкового дня (останній день попереднього місяця перед
    target_columns) у верхньому регістрі; "", якщо його немає чи він
    порожній."""
    reference = [col for col in date_columns if target_columns and col < target_columns[0]]
    return _cell_upper(row.get(reference[-1])) if reference else ""


# П.15 розд. XXXIV наказу МОУ №260 (ред. наказу №232, з 01.06.2026): за СЗЧ
# додаткова винагорода не виплачується "за місяць, у якому здійснено порушення, та
# за весь період самовільного залишення ..., включаючи місяць повернення".
# Звірено з текстом наказу 22.12.2026: колишнє правило рапорту "повернувся з
# СЗЧ - отримує кошти" йому суперечило (у БР воно лишається).
_SZCH_VALUE = "СЗЧ"


def _row_returned_from_szch_this_month(row, date_columns):
    """Чи людина цього (цільового) місяця повернулась із СЗЧ, що почався
    раніше: перший день місяця - СЗЧ (чи довідковий день попереднього місяця -
    СЗЧ, коли повернулась першого числа), а далі в місяці є непорожній день не
    зі статусом пункту "NOT_PAID" (Розп, Повер, 100 ...). Увесь місяць СЗЧ -
    не повернення (_row_szch_whole_month)."""
    target_columns = _target_month_date_columns(date_columns)
    if not target_columns:
        return False
    carried_over = (_cell_upper(row.get(target_columns[0])) == _SZCH_VALUE
                    or _reference_day_value(row, date_columns, target_columns) == _SZCH_VALUE)
    if not carried_over:
        return False
    for col in target_columns:
        text = _cell_upper(row.get(col))
        if text and not _is_not_paid_value(text):
            return True
    return False


# П.15 розд. XXXIV (абзац п'ятий): за вживання алкоголю, прибуття на службу чи
# виконання обов'язків у стані сп'яніння не виплачується "за місяць, у якому
# здійснено таке порушення". "Задув." бодай в один день місяця - увесь місяць
# без виплати, і коли "Задув." тягнеться з минулого місяця (рішення
# користувача 22.12.2026). Категорію впізнаємо за цими написаннями в її назві
# з книги налаштувань, тож нове написання, дописане туди ж, теж спрацює.
_ALCOHOL_SPELLINGS = frozenset({"ЗАДУВ.", "ЗАДУВ", "ЗАДУТ"})


def _is_alcohol_value(raw_value):
    """Чи комірка - категорія пункту "NOT_PAID", серед написань якої є
    "Задув." (будь-яке написання цієї категорії, напр. "задут")."""
    if not isinstance(raw_value, str):
        return False
    point, category_name = _resolve_category_point_and_name(raw_value)
    if point != _NOT_PAID_POINT:
        return False
    return bool({part.strip().upper() for part in str(category_name).split("|")} & _ALCOHOL_SPELLINGS)


def _row_has_alcohol_this_month(row, date_columns):
    """Чи в будь-який день цільового місяця (без довідкового дня попереднього)
    стоїть "Задув." (_is_alcohol_value)."""
    return any(_is_alcohol_value(row.get(col)) for col in _target_month_date_columns(date_columns))


def warn_zaduv_only_in_previous_month(rows_with_data, date_columns):
    """Жовте попередження для кожного, у кого "Задув." лише в довідковому дні
    попереднього місяця, а цей місяць без "Задув." (рішення користувача
    22.12.2026): цей місяць оплачується, але за п.15 розд. XXXIV наказу 260
    виплату знімають за місяць порушення - треба перевірити минулий місяць.
    Викликати ПІСЛЯ _blank_non_szch_days_for_szch_started_this_month: місяць,
    зіпсований іншим (СЗЧ), тоді вже не попереджається. date_columns - разом з
    довідковим днем (with_reference_day). Повертає ПІБ."""
    target_columns = _target_month_date_columns(date_columns)
    reference = [col for col in date_columns if target_columns and col < target_columns[0]]
    if not reference:
        return []
    warned = []
    for row in rows_with_data:
        if not _is_alcohol_value(row.get(reference[-1])):
            continue
        texts = [_cell_upper(row.get(col)) for col in target_columns]
        if not any(texts) or any(_is_alcohol_value(text) for text in texts if text):
            continue
        warned.append(row.get("ПІБ"))
        print_yellow(f"⚠ {row.get('ПІБ')}: «Задув.» у минулому місяці ({reference[-1]:%d.%m.%Y}) - цей місяць "
                     "оплачується. За п.15 розд. XXXIV наказу 260 виплату знімають за місяць порушення - "
                     "перевірте, що за минулий місяць її не виплачено.")
    return warned


# Останній абзац п.15 розд. XXXIV: заборона не діє, якщо людина протягом
# поточного місяця загинула, потрапила в полон, інтернована, безвісно відсутня
# чи отримала поранення, пов'язане із захистом Батьківщини. Статуси, якими це
# пише generator_timesheet: SPETSKONTYNGENT_STATUSES, "Загиб", лікування після
# бойового поранення ("100_ШПБП" - старе написання з книги налаштувань).
_SAME_MONTH_EVENT_VALUES = frozenset(
    {*_SPETSKONTYNGENT_NORMALIZED, "ЗАГИБ", "ЗАГИБ.", "БПШП", "100_БПШП", "100_ШПБП"}
)


def _row_has_same_month_event(row, date_columns):
    """Чи така подія сталася саме цього місяця: статус з
    _SAME_MONTH_EVENT_VALUES з'являється в місяці після дня з іншим, відомим
    статусом (першого числа - лише коли довідковий день заповнено іншим
    статусом). Місяць, що вже почався в полоні чи на лікуванні після
    поранення, - не подія цього місяця."""
    target_columns = _target_month_date_columns(date_columns)
    previous = _reference_day_value(row, date_columns, target_columns)
    for col in target_columns:
        text = _cell_upper(row.get(col))
        if text in _SAME_MONTH_EVENT_VALUES and previous and previous not in _SAME_MONTH_EVENT_VALUES:
            return True
        if text:
            previous = text
    return False


def _blank_non_szch_days_for_szch_started_this_month(rows_with_data, date_columns):
    """Аналог _exclude_by_szch_started_this_month ДЛЯ РАПОРТУ на додаткову
    винагороду (а не для БР) - НЕ виключає рядок людини ЦІЛКОМ, а ПОЗНАЧАЄ
    КОЖЕН її день місяця (date_columns) тим самим NOT_PAID-статусом (СЗЧ чи
    "Задув." - _is_not_paid_value, те саме узагальнення, що й у
    _row_started_szch_this_month вище) - так людина НЕ отримує оплату за
    жоден звичайний пункт (30/70/100/170/10) за ЖОДЕН день місяця (навіть ДО
    чи ПІСЛЯ фактичної появи СЗЧ/Задув. - "місяць зіпсований цілком"), і в
    "NOT_PAID" з'являється ОДНИМ суцільним рядком за ВЕСЬ місяць - підтверджено
    користувачем на реальному прикладі (ФАБІЯН: 10 звичайних днів, тоді
    "Задув." до кінця місяця - очікуваний ПЕРІОД у "NOT_PAID" - 01.09-30.09
    ЦІЛКОМ, а не лише фактичні 11.09-30.09 з буквальним "Задув." у комірці).

    РЕГРЕСІЯ (виявлено користувачем на цьому самому прикладі): попередня
    версія лише ПОРОЖНИЛА (None) дні ПОЗА буквальним NOT_PAID-статусом -
    людина не отримувала оплату за них, але вони взагалі зникали з рапорту
    (ні зі звичайного пункту, ні з "NOT_PAID"), тож період у "NOT_PAID"
    показував лише фактичні дні статусу, а не весь "зіпсований" місяць.

    Яким САМЕ текстом позначити дні ДО фактичної появи статусу - береться
    буквальне значення ПЕРШОГО (хронологічно) NOT_PAID-дня цього місяця (якщо
    впродовж місяця трапились ОБИДВІ категорії - напр. спершу СЗЧ, тоді
    Задув. - увесь місяць позначається ПЕРШОЮ з них; це свідомий, а не
    випадковий вибір - окрема категорія для кожного фрагмента тут не
    потрібна, бо підстава "NOT_PAID" однаково береться з ЗАГАЛЬНОЇ колонки
    "ПІДСТАВИ", а не з грошей/підстав, прив'язаних до конкретної назви
    категорії).

    Так само позначається місяць ПОВЕРНЕННЯ з СЗЧ, що почався раніше
    (_row_returned_from_szch_this_month): п.15 розд. XXXIV наказу 260 - не
    виплачувати "включаючи місяць повернення". У БР людина, що повернулась, і
    далі буває (_exclude_by_szch_started_this_month: кейс 3 і нюанс "ЗВРез" -
    як і раніше).

    Так само - місяць, у якому бодай один день "Задув." (_row_has_alcohol_this_month),
    навіть коли "Задув." тягнеться з минулого місяця: п.15, абзац п'ятий -
    не виплачувати "за місяць, у якому здійснено таке порушення". Увесь
    місяць "Задув." - як і раніше, людини в рапорті немає зовсім
    (_exclude_szch_whole_month).

    Рядок не чіпається, якщо людина цього ж місяця загинула, потрапила в полон,
    безвісно відсутня чи отримала бойове поранення (_row_has_same_month_event;
    останній абзац п.15): її дні рахуються за своїми пунктами, як у всіх.

    Якщо статус невиплати людини знімає таблиця "Винятки невиплати" (СЗЧ і
    Розп/РОЗП того ж місяця - _row_ignorable_not_paid_statuses за днями ДО
    заміни), усі дні порожніють: оплати немає, і в "NOT_PAID" людини теж
    немає. Раніше заміна ховала Розп, і людина, що пішла в СЗЧ цього місяця,
    з'являлась у NOT_PAID усупереч таблиці.

    Застосовується ПІСЛЯ _exclude_by_excluded_day_value (ПРВДБ) у виклику -
    людина з ОБОМА "СЗЧ, що почався цього місяця" і "ПРВДБ" (переведення в
    підрозділи бригади) уже виключена звідти цілком і сюди не доходить -
    ПРВДБ має пріоритет (підтверджено користувачем на реальному прикладі:
    людина повернулась з СЗЧ, а тоді була переведена - НЕ з'являється в
    "NOT_PAID", на відміну від решти таких самих випадків)."""
    result = []
    # Статус - цього місяця, а довідкового дня - лише коли в місяці його немає
    # (повернення з СЗЧ 1-го числа): "Задув." 31-го і СЗЧ з 10-го - це СЗЧ.
    status_columns = [*_target_month_date_columns(date_columns), *date_columns]
    for row in rows_with_data:
        spoiled = (_row_started_szch_this_month(row, date_columns)
                   or _row_returned_from_szch_this_month(row, date_columns)
                   or _row_has_alcohol_this_month(row, date_columns))
        if not spoiled or _row_has_same_month_event(row, date_columns):
            result.append(row)
            continue
        not_paid_value = next(
            (row.get(col) for col in status_columns if _is_not_paid_value(row.get(col))), None,
        )
        if _cell_upper(not_paid_value) in _row_ignorable_not_paid_statuses(row, date_columns):
            not_paid_value = None
        patched = dict(row)
        for col in date_columns:
            patched[col] = not_paid_value
        result.append(patched)
    return result


def _row_ignorable_not_paid_statuses(row, date_columns):
    """Підмножина ключів NOT_PAID_IGNORED_WHEN_CONFIRMED_BY (constants.py, У
    ВЕРХНЬОМУ РЕГІСТРІ - порівняння регістронезалежне з обох боків, бо сам
    NOT_PAID_IGNORED_WHEN_CONFIRMED_BY може містити мішаний регістр, як і
    решта статусів проєкту, напр. "Задув."/"Повер"), чиї "підтверджуючі"
    статуси дійсно трапляються десь серед date_columns цієї людини - САМЕ ЦІ
    статуси (а не всі можливі ключі словника) мають бути проігноровані ДЛЯ
    НЕЇ. Порядок появи в датах НЕ має значення - лише сам факт присутності
    ОБОХ значень (ігнорованого і хоч одного підтверджуючого) десь протягом
    місяця (реальний випадок, підтверджений користувачем - "РОЗП" не завжди
    лишається ОСТАННІМ хронологічно статусом, докстрінг
    NOT_PAID_IGNORED_WHEN_CONFIRMED_BY)."""
    values = set()
    for col in date_columns:
        raw_value = row.get(col)
        if raw_value is None or raw_value == "" or pd.isna(raw_value):
            continue
        values.add(str(raw_value).strip().upper())

    result = set()
    for ignored_status, confirming_statuses in NOT_PAID_IGNORED_WHEN_CONFIRMED_BY.items():
        normalized_ignored = ignored_status.strip().upper()
        normalized_confirming = {status.strip().upper() for status in confirming_statuses}
        if normalized_ignored in values and values & normalized_confirming:
            result.add(normalized_ignored)
    return result


def _blank_not_paid_days_confirmed_elsewhere(rows_with_data, date_columns):
    """Для КОЖНОЇ людини - замінює значення її комірок, що дорівнюють
    буквально ОДНОМУ з _row_ignorable_not_paid_statuses (НЕ всі дні людини й
    НЕ дні з "підтверджуючим" статусом) на None, ЩЕ ДО побудови категорій -
    "NOT_PAID" (build_category_rows) просто не бачить цих днів узагалі, тож
    для НИХ не з'являється ні рядок, ні попередження про відсутню підставу
    (generate_report_for_get_money._log_missing_legal_basis). Решта днів
    людини (зокрема самі "підтверджуючі" дні - вони й так зазвичай не
    належать НІЯКІЙ категорії - і будь-які ІНШІ, звичайні категорії)
    лишаються БЕЗ ЗМІН: ігнорується лише сама заміна конкретних статусів на
    None, а не людина цілком (на відміну від _exclude_by_szch_started_this_month
    вище, що прибирає рядок людини з рапорту ПОВНІСТЮ)."""
    result = []
    for row in rows_with_data:
        ignorable_statuses = _row_ignorable_not_paid_statuses(row, date_columns)
        if not ignorable_statuses:
            result.append(row)
            continue
        patched = dict(row)
        for col in date_columns:
            raw_value = patched.get(col)
            if raw_value is not None and not pd.isna(raw_value) and str(raw_value).strip().upper() in ignorable_statuses:
                patched[col] = None
        result.append(patched)
    return result


# Назви колонки ОБЛІК.xlsx з датою внесення в статус СПЕЦКОНТИНГЕНТ - обидва
# написання (те, що вже є у файлі, і те, як користувач описав його словами)
# підтримуються, той самий підхід, що й "ПІДСТАВА"/"ПІДСТАВИ" нижче. Спільна з
# checker_accounting.report_checker (звірка рапорту з ОБЛІК.xlsx) - визначена
# тут, а не там, бо build_category_rows ("Очк.БЗ" нижче) теж її потребує, а
# report_checker імпортує З цього модуля (не навпаки).
_DISAPPEARANCE_DATE_COLUMN_NAMES = ("ДАТА ЗНИКНЕННЯ", "ДАТА В СТАТУС СПЕЦКОНТИНГЕНТУ")


def oblik_disappearance_date(person_row):
    """Значення колонки "ДАТА ЗНИКНЕННЯ"/"ДАТА В СТАТУС СПЕЦКОНТИНГЕНТУ" (обидва
    написання) з рядка ОБЛІК.xlsx, чи None, якщо жодної з колонок немає взагалі."""
    for column_name in _DISAPPEARANCE_DATE_COLUMN_NAMES:
        if column_name in person_row:
            return person_row[column_name]
    return None


def _parsed_disappearance_date(person_row):
    """date() зі значення oblik_disappearance_date, чи None - колонки немає
    взагалі, значення порожнє, чи воно в форматі, якого to_date не розпізнає.
    ЄДИНЕ джерело "чи є в людини дата зникнення" - і для _disappearance_accrual_dates
    (дати участі "Очк.БЗ") нижче, і для build_category_rows (текст колонки
    "Дата зникнення" таблиці "100_СПЕЦКОНТИНГЕНТ") - обидва мають вважати
    "немає дати" рівно однаково, інакше одна людина могла б отримати рядок в
    ОДНІЙ з двох, але не в іншій, без жодної видимої причини."""
    raw_date = oblik_disappearance_date(person_row)
    if raw_date is None or (not isinstance(raw_date, str) and pd.isna(raw_date)):
        return None
    try:
        return to_date(raw_date)
    except ValueError:
        return None


def _disappearance_date_text(person_row):
    """Текст (ДД.ММ.РРРР) для колонки "Дата зникнення" таблиці
    "100_СПЕЦКОНТИНГЕНТ" - "", якщо _parsed_disappearance_date не знайшла
    дати (exclude_rows_without_disappearance_date нижче виключає такий рядок
    з рапорту цілком, з попередженням у термінал - див. її docstring)."""
    parsed = _parsed_disappearance_date(person_row)
    return parsed.strftime("%d.%m.%Y") if parsed else ""


def _raise_if_multiple_alternate_columns_present(rows_with_data, names):
    """Помилка, якщо в rows_with_data одночасно присутні ХОЧ ДВІ з канонічних names -
    викликається лише коли names (column_basis_from_tracking категорії) називає кілька
    альтернативних написань однієї й тієї самої колонки (рішення користувача)."""
    canonical_names = [canonical_column_name(name) for name in names]
    present_columns = {
        canonical_column_name(key)
        for row in rows_with_data
        for key in row
        if isinstance(key, str)
    }
    present = [name for name, canon in zip(names, canonical_names) if canon in present_columns]
    if len(present) > 1:
        raise ValueError(
            "У файлі одночасно є кілька колонок для однієї й тієї самої підстави: "
            f"{', '.join(present)}. Має бути лише одна - перейменуйте чи видаліть зайву колонку в ОБЛІК.xlsx."
        )


def build_pidstavy_extra_grounds_by_person(rows_with_data, column_names=()):
    """{нормалізований ПІБ: [текст колонки підстави]} для КОЖНОЇ людини, у кого
    ХОЧ ОДНА з column_names є в ОБЛІК.xlsx і непорожня для неї - передається як
    extra_grounds_by_person в build_category_rows, тож ця підстава завжди
    додається до тексту "Підстава для виплати"/"для не виплати" людини, поруч
    з усім іншим (БР, grounds, general) - саме так, як і для решти джерел
    extra_lines у build_legal_basis_text.

    column_names - значення поля "column_basis_from_tracking" конкретної категорії
    MONEY_REPORT_CATEGORIES/COMMANDER_MONEY_REPORT_CATEGORIES (через
    basis_source_for_point нижче) - category_name=None (своєї колонки немає) дає
    basis_names=() за замовчуванням, тож виклик просто нічого не додає нікому
    (не помилка). У БУДЬ-ЯКІЙ формі запису (рядок з комою чи без, кортеж, список,
    множина; регістр і пробіли не важливі) - нормалізується через column_names_of
    (utils/column_names.py), тож одиночний рядок не розбивається на літери.

    Немає жодної з column_names у файлі, чи всі порожні для когось - людина
    просто відсутня в результаті (тобто до її підстави нічого не додається - не
    помилка й не порожній рядок серед інших рядків підстави).

    column_names називає КІЛЬКА альтернативних написань (напр. "ПІДСТАВИ
    ШПБПДЛ"/"ПІДСТАВИ БПШПДЛ" - те саме column_basis_from_tracking) і в файлі
    одночасно присутні ХОЧ ДВІ з них - помилка (рішення користувача):
    незрозуміло, яку з колонок брати, файл потрібно виправити (лишити рівно
    одну)."""
    names = column_names_of(column_names)
    if len(names) > 1:
        _raise_if_multiple_alternate_columns_present(rows_with_data, names)
    result = {}
    for row in rows_with_data:
        values = _canonical_row_values(row)
        raw_value = None
        for name in names:
            candidate = values.get(name)
            if candidate is not None and not pd.isna(candidate):
                raw_value = candidate
                break
        if raw_value is None:
            continue
        text = str(raw_value).strip()
        if not text:
            continue
        result[normalize_name(row.get("ПІБ", ""))] = [text]
    return result


def _canonical_row_values(row):
    """{канонічна назва колонки: значення} - пошук за назвою з реєстру не залежить від регістру
    й пробілів у заголовку ОБЛІК.xlsx (ті самі правила, що й у detect_personel_list_columns_letters)."""
    return {canonical_column_name(key): value for key, value in row.items() if isinstance(key, str)}


def basis_source_for_point(point, categories=None):
    """Звідки брати підставу пункту, за полем "column_basis_from_tracking" категорій
    point у categories (constants.MONEY_REPORT_CATEGORIES за замовчуванням, або
    constants.COMMANDER_MONEY_REPORT_CATEGORIES):
    ("basis", names) - пункт вимагає власну підставу (required_basis=True в усіх
                       категоріях, що задали column_basis_from_tracking - людина
                       без непорожньої підстави виключається з пункту цілком);
    ("own", names)   - власна колонка без виключення (required_basis=False, напр. пункт 10);
    ("general", ())  - жодна категорія пункту не задала column_basis_from_tracking -
                       підстава йде із загальних колонок ("ПІДСТАВИ ДЛЯ ІНШИХ СИТУАЦІЙ" тощо).

    "column_basis_from_tracking" МОЖЕ бути задане і РАЗОМ З усіма названими
    категоріями пункту - прямо на рівні самого пункту (поруч із "general", а
    не всередині якоїсь категорії) - якщо кілька категорій одного пункту
    ділять ОДНУ й ту саму колонку (напр. "NOT_PAID" - "СЗЧ"/"Задув."/"Арешт"),
    досить дописати її РАЗ на пункт, замість повторювати в кожній категорії.

    Категорія успадковує значення пункту, якщо її ВЛАСНЕ "column_basis_from_tracking" -
    None (байдуже, чи ключ присутній з None, чи взагалі відсутній - ОБИДВА випадки
    рівнозначні: None завжди означає "немає чого сказати на рівні категорії, бери
    значення пункту", а не "точно без колонки" - якщо в пункту взагалі немає
    власного значення, результат так само None/без колонки). Категорія з
    НЕПОРОЖНІМ власним значенням перевизначає його для себе одної (напр. якщо
    пізніше знадобиться ОКРЕМА колонка лише для одного підстатусу).

    Пункту немає в categories - "general". Категорії пункту задають РІЗНІ
    (непорожні) column_basis_from_tracking чи різні required_basis між собою -
    помилка (яку саме колонку/поведінку тоді брати для пункту в цілому -
    незрозуміло)."""
    categories = MONEY_REPORT_CATEGORIES if categories is None else categories
    if point not in categories:
        return "general", ()
    point_categories = categories[point]
    point_level_tracking = point_categories.get("column_basis_from_tracking")
    names_seen = set()
    required_seen = set()
    for category_name, config in point_categories.items():
        if category_name == "general" or not isinstance(config, dict):
            continue
        raw_value = config.get("column_basis_from_tracking")
        if raw_value is None:
            raw_value = point_level_tracking
        if raw_value is None:
            continue
        names_seen.add(column_names_of(raw_value))
        required_seen.add(bool(config.get("required_basis", True)))
    if not names_seen:
        return "general", ()
    if len(names_seen) > 1:
        raise ValueError(
            f"Пункт {point!r}: категорії задають різні column_basis_from_tracking - "
            "має бути одна й та сама колонка для всіх категорій пункту."
        )
    if len(required_seen) > 1:
        raise ValueError(
            f"Пункт {point!r}: категорії з column_basis_from_tracking мають різні "
            "required_basis - має бути однаковим для всіх категорій пункту."
        )
    names = next(iter(names_seen))
    if not names:
        raise ValueError(f"Для пункту {point!r} у column_basis_from_tracking не вказано жодної назви колонки ОБЛІК.xlsx.")
    kind = "basis" if next(iter(required_seen)) else "own"
    return kind, names


def basis_required_points(categories=None):
    """{пункти з categories, чия власна column_basis_from_tracking ВИМАГАЄ підставу
    (required_basis=True) - basis_source_for_point(point, categories) повертає "basis"}.
    Замінює колишню константу BASIS_REQUIRED_POINTS: набір більше не окремий реєстр,
    а похідний від самих категорій."""
    categories = MONEY_REPORT_CATEGORIES if categories is None else categories
    return {point for point in categories if basis_source_for_point(point, categories)[0] == "basis"}


def _commander_and_tvo_pibs(rows_with_data, rows_with_tvo_data, date_columns, narrator_row):
    """{normalize_name(ПІБ), ...} - РІВНО ті, хто фігурує в рапорті КБ/ТВО
    (generate_report_for_commander_money.py._collect_commander_rows) цього
    місяця - спільне обчислення для _exclude_commander_and_tvo (звичайний
    рапорт - без НИХ) і _keep_only_commander_and_tvo (рапорт КБ/ТВО - ЛИШЕ
    ВОНИ, для розділу "Прошу внести зміни..." саме цього рапорту).

    narrator_row - хто ПІДПИСУЄ рапорт КБ/ТВО (find_higher_commander на
    "сьогодні", рахує викликач) - підтверджено користувачем: якщо підписує
    штатний командир (без позначки ТВО) - рапорт КБ/ТВО НЕ містить жодного
    ТВО (_collect_commander_rows), тож жоден ТВО й не виключається зі
    звичайного рапорту - лишається в ньому як звичайний підлеглий (навіть
    якщо реально був ТВО частину місяця, але зараз, "сьогодні", уже не
    підписує). Лише коли підписує ТВО - виключаються І він (за ввесь
    звітний період - людина, що взагалі БУЛА ТВО хоч частину місяця, не має
    лишитись частково видимою в обох рапортах одразу), І штатний командир."""
    regular_pibs = {
        normalize_name(row.get("ПІБ", "")) for row in rows_with_data if row.get("ПОСАДА") == HIGHER_COMMANDER_TITLE
    }
    if not narrator_row.get("ТВО", False):
        return regular_pibs
    tvo_commander_pibs = get_tvo_commander_pibs(rows_with_tvo_data, HIGHER_COMMANDER_TITLE, date_columns[0], date_columns[-1])
    return tvo_commander_pibs | regular_pibs


def _exclude_commander_and_tvo(rows_with_data, rows_with_tvo_data, date_columns, narrator_row, exclusions=None):
    """Прибирає з рапорту РІВНО тих, хто фігурує в рапорті КБ/ТВО цього місяця
    (_commander_and_tvo_pibs, узгоджено з narrator_row - хто його підписує) -
    для них є окремий рапорт від першої особи (generate_report_for_commander_money.py).

    exclusions - money_report_helpers.record_exclusion, опційний збір для
    окремого .xlsx "хто не потрапив у рапорт - причина"."""
    excluded_pibs = _commander_and_tvo_pibs(rows_with_data, rows_with_tvo_data, date_columns, narrator_row)
    kept, removed = [], []
    for row in rows_with_data:
        (removed if normalize_name(row.get("ПІБ", "")) in excluded_pibs else kept).append(row)
    for row in removed:
        record_exclusion(
            exclusions, row, "Штатний командир/ТВО - окремий рапорт від першої особи",
            period=_format_period(date_columns),
        )
    return kept


def _keep_only_commander_and_tvo(rows_with_data, rows_with_tvo_data, date_columns, narrator_row):
    """Обернене до _exclude_commander_and_tvo - лишає ЛИШЕ тих, хто фігурує в
    рапорті КБ/ТВО цього місяця (_commander_and_tvo_pibs). Для розділу "Прошу
    внести зміни..." рапорту КБ/ТВО (generate_report_for_commander_money.py) -
    підтверджено користувачем: КБ/ТВО не фігурують у секціях змін ГОЛОВНОГО рапорту
    (той пишеться від третьої особи про підлеглих), але якщо в них самих є зміни
    за попередній місяць - ці зміни мають потрапити в ЇХНІЙ власний рапорт."""
    included_pibs = _commander_and_tvo_pibs(rows_with_data, rows_with_tvo_data, date_columns, narrator_row)
    return [row for row in rows_with_data if normalize_name(row.get("ПІБ", "")) in included_pibs]


def get_date_columns(column_names_personel):
    return sorted(col for col in column_names_personel if isinstance(col, datetime))


def _resolve_category_point_and_name(raw_text):
    """Знаходить (точку, КАНОНІЧНУ назву категорії з MONEY_REPORT_CATEGORIES) для
    довільного тексту БЕЗ урахування регістру (напр. "ртгр" чи "РТГР" теж знайдуть
    "РТГр"; "задув" чи "задут" знайдуть "Задув.|задув|задут" - див.
    _category_name_matches) - або (None, None), якщо такої категорії немає в
    жодній точці. "БЗ"/"полон"/"Інт" - одна категорія (SPETSKONTYNGENT_STATUSES)."""
    normalized = str(raw_text).strip().upper()
    for value in _category_lookup_values(normalized):
        for point, point_categories in MONEY_REPORT_CATEGORIES.items():
            for category_name, config in point_categories.items():
                if category_name == "general" or not isinstance(config, dict):
                    continue
                if _category_name_matches(category_name, value):
                    return point, category_name
    return None, None


def resolve_day_value_and_category(raw_cell_value, base_status_category):
    """Визначає (значення дня, категорія дня) для ОДНІЄЇ комірки дати з ОБЛІК.xlsx.

    Звичайний випадок - число (30 чи 100, тобто один із ключів MONEY_REPORT_CATEGORIES):
    значення дня - воно саме, а категорія дня - базовий статус людини (з колонки
    СТАТУС, resolve_status_category) - працює так само, як і раніше.

    Якщо ж замість числа в комірці стоїть ТЕКСТ, що збігається (без урахування
    регістру) з назвою якоїсь категорії в MONEY_REPORT_CATEGORIES (напр. "РТГр") -
    цей ОДИН день примусово належить саме цій категорії (незалежно від колонки
    СТАТУС, яка описує решту місяця), а значення дня визначається автоматично -
    точка (30 чи 100), під якою ця категорія описана. Це дозволяє позначити окремі
    дні винятком без окремої таблиці періодів - так само, як дні відпустки вже
    позначають текстом (ВП/ВД/ВЛК) замість числа.

    Інакше (відпустка, порожньо, нерозпізнаний текст) - (None, None): день не
    рахується в жодній категорії."""
    if raw_cell_value in MONEY_REPORT_CATEGORIES:
        return raw_cell_value, base_status_category

    if isinstance(raw_cell_value, str):
        point, category_name = _resolve_category_point_and_name(raw_cell_value)
        if point is not None:
            return point, category_name

    return None, None


def build_period_text_and_days(dates):
    """З відсортованого списку datetime повертає (текст періоду, кількість днів),
    групуючи послідовні дні в діапазони "ДД.ММ.РРРР-ДД.ММ.РРРР", розділені "; "."""
    if not dates:
        return "", 0

    ranges = []
    start = prev = dates[0]
    for current in dates[1:]:
        if (current - prev).days == 1:
            prev = current
            continue
        ranges.append((start, prev))
        start = prev = current
    ranges.append((start, prev))

    period_text = "; ".join(
        f"{start.strftime('%d.%m.%Y')}-{end.strftime('%d.%m.%Y')}" for start, end in ranges
    )
    return period_text, len(dates)


def build_day_value_periods(row, date_columns):
    """Для ОДНОГО рядка ОБЛІК.xlsx групує дні за ТОЧНИМ значенням комірки - в
    {значення: (текст періоду, кількість днів)} - але лише те, що САМЕ ПО СОБІ
    НЕ розпізнається MONEY_REPORT_CATEGORIES (resolve_day_value_and_category):
    коди відпустки/відрядження (ВП/ВД/ВЛК/ПРВДВЧ тощо), нерозпізнаний текст. Числа-точки
    (зараз 30/100) і назви категорій (ЖИТТЄДІЯЛЬНІСТЬ/РТГр/БД(СЗ)/... - зараз) уже
    й так потрапляють у сам рапорт, тож тут не показуються - похідне виключно від
    MONEY_REPORT_CATEGORIES, тож нові точки (напр. 70/170) чи категорії, додані туди
    пізніше, автоматично перестануть тут з'являтися без зміни цієї функції.

    Суто діагностика (для логування) - жодної фільтрації за статусом чи участю тут
    немає, на відміну від build_category_rows. Порожні комірки (None, "", NaN - пусті
    клітинки Excel читаються як float('nan'), не None) пропускаються."""
    dates_by_value = {}
    for col in date_columns:
        raw_value = row.get(col)
        if raw_value is None or raw_value == "" or pd.isna(raw_value):
            continue
        recognized_value, _ = resolve_day_value_and_category(raw_value, None)
        if recognized_value is not None:
            continue
        dates_by_value.setdefault(raw_value, []).append(col)

    return {
        value: build_period_text_and_days(sorted(dates))
        for value, dates in dates_by_value.items()
    }


def _blank_day_period(row, date_columns):
    """Текст періоду ("ДД.ММ.РРРР-ДД.ММ.РРРР[; ...]") з ПОРОЖНІХ комірок row
    серед date_columns (None/""/NaN), чи "" - якщо порожніх немає."""
    blank_dates = sorted(
        col for col in date_columns
        if row.get(col) is None or row.get(col) == "" or (not isinstance(row.get(col), str) and pd.isna(row.get(col)))
    )
    period_text, _days = build_period_text_and_days(blank_dates)
    return period_text


def record_uncovered_day_exclusions(rows_with_data, date_columns, exclusions):
    """Додає в exclusions (ТОЙ САМИЙ .xlsx "хто не потрапив у рапорт") по
    одному запису на КОЖЕН період людини, чиї дні НЕ потрапили в сам рапорт з
    жодної ІНШОЇ вже залогованої причини - build_day_value_periods (статус
    комірки не розпізнається жодною категорією MONEY_REPORT_CATEGORIES, напр.
    "Навч"/"ВПСЗ"/"ВД"/"ПРВДВЧ" тощо) і _blank_day_period (комірка взагалі
    порожня - "немає статусу") - підтверджено користувачем на реальних
    прикладах (СТАДНІК Навч, ПОСТНІКОВ ВПСЗ, АНДРІЯНОВ - порожні комірки).

    Людина, що вже МАЄ хоч один запис в exclusions (з будь-якої ІНШОЇ причини -
    напр. ПРВДБ чи "весь місяць" з record_month_long_status_exclusions) -
    ПРОПУСКАЄТЬСЯ: та сама подія вже задокументована (той самий принцип
    дедуплікації, що й там). Жодної дії, якщо exclusions - None."""
    if exclusions is None:
        return
    already_recorded = {normalize_name(item["ПІБ"]) for item in exclusions}
    for row in rows_with_data:
        normalized_pib = normalize_name(row.get("ПІБ", ""))
        if normalized_pib in already_recorded:
            continue
        unrecognized = build_day_value_periods(row, date_columns)
        blank_period = _blank_day_period(row, date_columns)
        if not unrecognized and not blank_period:
            continue
        already_recorded.add(normalized_pib)
        for value, (period_text, _days) in unrecognized.items():
            record_exclusion(exclusions, row, f"Статус \"{value}\" не входить до жодної категорії виплати", period=period_text, status=str(value))
        if blank_period:
            record_exclusion(exclusions, row, "Немає статусу (порожня комірка ОБЛІК.xlsx)", period=blank_period)


def _lines_for_period(references, period_start, period_end):
    """Повертає рядки з `references` (список {"start", "end", "lines", ...} - як
    constants.MONEY_REPORT_GENERAL_REFERENCES чи "grounds" категорії), чий діапазон
    дії перетинається з [period_start; period_end]."""
    # to_date() повертає date, а дати участі (колонки ОБЛІК.xlsx) - datetime,
    # тож зводимо обидва боки до date перед порівнянням.
    period_start = to_date(period_start)
    period_end = to_date(period_end)

    lines = []
    for ref in references:
        ref_start = to_date(ref["start"])
        ref_end = to_date(ref["end"]) if ref.get("end") else period_end
        if ref_start <= period_end and ref_end >= period_start:
            lines.extend(ref.get("lines", []))
    return lines


# "посилання_бат" зберігається як готовий текст "NNN від ДД.ММ.РРРР" - той самий
# батальйонний наказ, що для ІНШОЇ дати вже міг потрапити в 'бат' цього ж словника
# (наказ від дня X часто згадується як "посилання" в записі пізнішого дня Y).
# Витягуємо сам НОМЕР, щоб дедуплікувати його РАЗОМ з 'бат' (за номером, так само,
# як і дедуплікація в межах самого 'бат' - той самий номер може стояти в кількох
# датах поспіль, це один багатоденний наказ, а не кілька) - інакше той самий
# наказ друкується двічі різним форматуванням (напр. "№ 87 від 01.07.2026" і,
# окремо, "№87 від 01.07.2026").
_DOC_NUM_RE = re.compile(r"^\s*(\d+)\s*від\s*\d{2}\.\d{2}\.\d{4}\s*$")


def build_brs_chain_lines(dates):
    """'бат' + 'посилання_бат' + 'посилання_брг' з constants.NUMBER_OF_DOCUMENTS_BRS_EVERY_WEEK,
    у цьому пріоритеті, для набору дат участі (дедуплікація за номером наказу -
    'бат' і 'посилання_бат' можуть називати ОДИН і той самий наказ; хронологічний
    порядок появи). Поля 'бз_бат'/'бз_брг' (constants.NUMBER_OF_DOCUMENTS_BRS_SAVE)
    свідомо не використовуються - це номери щоденних розпоряджень з безпеки
    застосування військ, не підстава для виплати."""
    ref_bat_num_lines, ref_bat_lines, ref_brg_lines = [], [], []
    seen_bat_numbers, seen_brg = set(), set()

    for date in dates:
        date_str = date_to_str(date)
        entry = NUMBER_OF_DOCUMENTS_BRS_EVERY_WEEK.get(date_str, {})

        bat_num = entry.get("бат")
        if bat_num and bat_num not in seen_bat_numbers:
            seen_bat_numbers.add(bat_num)
            ref_bat_num_lines.append(f"БР {SHORT_UNIT_BATTALION} {SHORT_UNIT_BRIGADE} №{bat_num} від {date_str}")

        posylannia_bat = entry.get("посилання_бат")
        if posylannia_bat:
            match = _DOC_NUM_RE.match(posylannia_bat)
            num = match.group(1) if match else posylannia_bat
            if num not in seen_bat_numbers:
                seen_bat_numbers.add(num)
                ref_bat_lines.append(f"БР {SHORT_UNIT_BATTALION} {SHORT_UNIT_BRIGADE} №{posylannia_bat}")

        posylannia_brg = entry.get("посилання_брг")
        if posylannia_brg and posylannia_brg not in seen_brg:
            seen_brg.add(posylannia_brg)
            ref_brg_lines.append(f"БР {SHORT_UNIT_BRIGADE} №{posylannia_brg}")

    return ref_bat_num_lines + ref_bat_lines + ref_brg_lines


def _build_brs_chain_lines_from_selected_folder(dates):
    """Аналог build_brs_chain_lines, але з constants.NUMBER_OF_DOCUMENTS_BRS_EVERY_DAY
    (щоденні номери БАТ/БРГ - заповнюються через "Зчитати обрану папку з документами
    (для номерів БАТ / БЗ)?" при генерації, а не тижневі NUMBER_OF_DOCUMENTS_BRS_EVERY_WEEK) -
    для категорій з "use_brs_from_selected_folder": True (напр. МЕДИК пункту 100: підстава -
    щоденні бойові розпорядження за КОЖЕН робочий день, а не один тижневий наказ на весь період).

    Якщо папку з документами не зчитували цього запуску (відповідь "Ні" на питання
    вище) - записи NUMBER_OF_DOCUMENTS_BRS_EVERY_DAY лишаються порожніми ('бат'/'брг' -
    '' чи відсутні), і ця функція просто поверне порожній список - build_legal_basis_text
    тоді дасть порожню підставу, а _log_missing_legal_basis (generate_report_for_get_money.py)
    повідомить про це окремим, зрозумілішим повідомленням."""
    ref_bat_lines, ref_brg_lines = [], []
    seen_bat_numbers, seen_brg_numbers = set(), set()

    for date in dates:
        date_str = date_to_str(date)
        entry = NUMBER_OF_DOCUMENTS_BRS_EVERY_DAY.get(date_str, {})

        bat_num = entry.get("бат")
        if bat_num and bat_num not in seen_bat_numbers:
            seen_bat_numbers.add(bat_num)
            ref_bat_lines.append(f"БР {SHORT_UNIT_BATTALION} {SHORT_UNIT_BRIGADE} №{bat_num} від {date_str}")

        brg_num = entry.get("брг")
        if brg_num and brg_num not in seen_brg_numbers:
            seen_brg_numbers.add(brg_num)
            ref_brg_lines.append(f"БР {SHORT_UNIT_BRIGADE} №{brg_num} від {date_str}")

    return ref_bat_lines + ref_brg_lines


def resolve_category_config(point, category_name, categories=None):
    """Будує готовий category_config (як очікує build_legal_basis_text/build_category_rows:
    {"grounds", "use_brs", "use_brs_from_selected_folder", "general", "required_basis"}) для
    категорії category_name у точці point (30 чи 100) з categories (за замовчуванням -
    constants.MONEY_REPORT_CATEGORIES, для головного рапорту; звіт на командира/ТВО
    передає constants.COMMANDER_MONEY_REPORT_CATEGORIES, аби мати НЕЗАЛЕЖНІ від головного
    рапорту підстави) - підставляючи в "general" СПІЛЬНИЙ (для обох точок) список цієї ж
    categories, за винятком записів, чиї "id" перелічені в "exclude_general" цієї
    категорії ("all" - виключити геть усі загальні підстави).

    "required_basis": False (напр. у пункті 10к - "виконання обов'язків військової
    служби", без прив'язки до конкретного БР/наказу) означає, що для цієї категорії
    порожня "Підстава для виплати" - ОЧІКУВАНА, а не помилка: _log_missing_legal_basis
    не попереджає про такі рядки. За замовчуванням (якщо категорія не вказала явно) -
    True, тобто підстава очікується заповненою."""
    if categories is None:
        categories = MONEY_REPORT_CATEGORIES
    point_config = categories[point]
    category = point_config[category_name]
    general_list = point_config.get("general", [])
    exclude = category.get("exclude_general", [])

    if exclude == "all":
        resolved_general = []
    else:
        excluded_ids = set(exclude)
        resolved_general = [entry for entry in general_list if entry.get("id") not in excluded_ids]

    return {
        "grounds": category.get("grounds", []),
        "use_brs": category.get("use_brs", False),
        "use_brs_from_selected_folder": category.get("use_brs_from_selected_folder", False),
        "general": resolved_general,
        "required_basis": category.get("required_basis", True),
    }


def _merge_preserving_file_order(rows_with_data, *row_lists):
    """Об'єднує кілька списків рядків (кожен - результат ОКРЕМОГО виклику
    build_category_rows для однієї категорії, вже впорядкований за файлом ОБЛІК.xlsx
    у межах ЦІЄЇ категорії) в один спільний список, зберігаючи порядок ОБЛІК.xlsx
    для ВСІХ рядків разом - а не групуючи по категоріях одну за одною. Якщо одна й та
    сама людина потрапила кількома рядками (різні категорії різних днів - напр. була
    ЗВРЕЗ, потім БД(СЗ)), стабільне сортування лишає її рядки в тому порядку, в якому
    вони вже прийшли (без додаткового перевпорядкування між собою)."""
    file_index = {normalize_name(row.get("ПІБ", "")): i for i, row in enumerate(rows_with_data)}
    combined = [row for rows in row_lists for row in rows]
    combined.sort(key=lambda row: file_index.get(normalize_name(row["ПІБ"]), len(rows_with_data)))
    return combined


def merge_rows_per_person(rows):
    """Одна людина - ОДИН рядок у секції пункту. Рядки однієї людини з різних категорій
    (напр. її дні "170_РТГр" через cross-tier і дні "100_РТГр" - обидва в секції
    "100_РТГр") зливаються: дні й період - ОБ'ЄДНАННЯ її днів (період перераховується з
    них, без подвоєння), підстави - без повторів, у порядку першої появи. Порядок першої
    появи людини в списку зберігається. Внутрішній ключ "_ДАТИ" (build_category_rows)
    прибирається з усіх рядків."""
    groups = {}
    for row in rows:
        groups.setdefault(normalize_name(row.get("ПІБ", "")), []).append(row)
    return [_merged_person_row(group) for group in groups.values()]


def _merged_person_row(group):
    merged = {key: value for key, value in group[0].items() if key != "_ДАТИ"}
    if len(group) == 1:
        return merged

    dates = sorted({day for row in group for day in row["_ДАТИ"]})
    period_text, days_count = build_period_text_and_days(dates)
    basis_lines = [line for row in group for line in row["ПІДСТАВА"].split("\n") if line]
    merged.update({
        "ПЕРІОД": period_text,
        "ДНІ": days_count,
        "ПІДСТАВА": "\n".join(dict.fromkeys(basis_lines)),
        "_ПІДСТАВА_ОБОВ'ЯЗКОВА": any(row["_ПІДСТАВА_ОБОВ'ЯЗКОВА"] for row in group),
        "_ВИКОРИСТОВУЄ_ОБРАНУ_ПАПКУ": any(row["_ВИКОРИСТОВУЄ_ОБРАНУ_ПАПКУ"] for row in group),
    })
    return merged


# Точки з поведінкою, яку НЕМОЖЛИВО вивести із самої структури categories (це не
# дані, а бізнес-правило) - винятки задаються тут явно, в коді. Додавання БУДЬ-ЯКОЇ
# ІНШОЇ, звичайної точки в MONEY_REPORT_CATEGORIES/COMMANDER_MONEY_REPORT_CATEGORIES
# (плюс відповідний ключ "{point}_SECTION"/"COMMANDER_{point}_SECTION" у STATIK JSON)
# підхоплюється _build_categories (і content/report_changes.py) АВТОМАТИЧНО, без
# жодних змін коду.
# "70_РТГр"/"170_РТГр" - НАЗВАНІ категорії ВСЕРЕДИНІ пунктів 70/170 (форсуються
# буквальним текстом у комірці дня - resolve_day_value_and_category), на відміну
# від "100_РТГр" - ОКРЕМОГО пункту (не категорії пункту 100). Через це "зайвий"
# рядок пункту 100 для 70_РТГр/170_РТГр-в/сл (_COMBINED_TARGET_CELL_VALUES[100]
# нижче - хто отримав 70/170, автоматично отримує рядок і в 100-й) досі падав у
# ЗАГАЛЬНИЙ catch-all "БД(СЗ)"/"МЕДИК" пункту 100, а не в секцію "100_РТГр" разом
# з рештою РТГр (де опиняється лише той, чия комірка буквально "100_РТГр") -
# підтверджено користувачем на реальному прикладі: в/сл, чиї дні - буквально
# "170_РТГр", має бути РАЗОМ з рештою (чиї дні - буквально "100_РТГр") у секції
# "100_РТГр", а не в загальній "100". Бізнес-правило (не структура даних), тож - явний виняток
# тут, як і _COMBINED_TARGET_CELL_VALUES нижче: (1) catch-all пункту 100 більше
# НЕ приймає ці дві категорії (resolve_reportable_categories), (2)
# rtgr_cross_tier_rows будує для них ОКРЕМИЙ додатковий рядок САМЕ в "100_РТГр".
#
# Написання: з листопада 2026 налаштування й реальний ОБЛІК.xlsx пишуть номер
# пункту ПІСЛЯ "РТГр" ("РТГр_100", "РТГр_170", "РТГр_30"), а колись - перед ним
# ("100_РТГр", "170_РТГр"). Перейменування торкнулось лише назв у налаштуваннях,
# а ці сталі лишились старими, тож правило мовчки не спрацьовувало. Назви тепер
# - дані користувача (книга налаштувань), тож визнаються обидва написання.
_RTGR_CROSS_TIER_SOURCE_CATEGORIES = {"70_РТГр", "РТГр_70", "170_РТГр", "РТГр_170"}
_RTGR_CROSS_TIER_TARGET_POINTS = ("РТГр_100", "100_РТГр")
_RTGR_CROSS_TIER_CELL_VALUES = {70, 170}


def rtgr_cross_tier_target_point(categories):
    """Пункт РТГр секції 100 у categories ("РТГр_100" чи колишнє "100_РТГр") -
    або None, якщо такого пункту немає (напр. рапорт командира)."""
    return next((point for point in _RTGR_CROSS_TIER_TARGET_POINTS if point in categories), None)


_COMBINED_TARGET_CELL_VALUES = {
    # Пункт 100 рахує ще й дні 70/170 (додатковий рядок з власною, 100-ю підставою) -
    # хто отримав компенсацію за 70 чи 170, автоматично отримує ще й рядок у 100-й.
    100: {70, 100, 170},
}


# Пріоритет пунктів рапорту - НЕ за зростанням номера, а в цьому фіксованому
# порядку (бізнес-правило, не структура даних - тож задається явно, тут).
_POINT_PRIORITY_ORDER = [30, 100, 70, 170, 10]


def _ordered_points(categories, priority_order=_POINT_PRIORITY_ORDER):
    """Порядок пунктів рапорту: спершу ВІДОМІ пункти з priority_order (за замовчуванням
    _POINT_PRIORITY_ORDER - 30, 100, 70, 170, 10), у цьому фіксованому пріоритеті, -
    лише ті з них, що фактично є в categories (відсутній пункт просто пропускається,
    наступний за пріоритетом підіймається вище - перелік коротшає, а не ламається);
    далі - БУДЬ-ЯКІ ІНШІ пункти categories (напр. нова точка "50", додана лише в
    MONEY_REPORT_CATEGORIES без жодних змін коду), за зростанням номера. Це та сама
    гарантія "додати нову точку без жодних змін коду", що й раніше (_build_categories) -
    просто порядок відомих точок тепер підпорядкований priority_order, а не номеру.

    priority_order - окремо переданий список дозволяє розділу "Прошу внести зміни..."
    (content/report_changes.py) мати СВІЙ пріоритет нумерації додатків (100->50->30->...),
    відмінний від пріоритету звичайних пунктів рапорту (_POINT_PRIORITY_ORDER).

    Номер пункту зазвичай число (30/100/...), але може бути й довільним рядком
    (напр. "100_ШП" - окрема категорія, не прив'язана до числового пункту виплати) -
    сортування "інших" пунктів рахує ЧИСЛА одним блоком (за зростанням, як і
    раніше), а РЯДКИ - іншим, окремим блоком після них (за алфавітом), щоб не
    порівнювати int з str напряму (сама по собі TypeError)."""
    known = [point for point in priority_order if point in categories]
    other = sorted(
        (point for point in categories if point not in priority_order),
        key=lambda point: (0, point) if isinstance(point, int) else (1, str(point)),
    )
    return known + other


def resolve_reportable_categories(point, categories):
    """Повертає впорядкований список специфікацій категорій ОДНОГО пункту point, які
    МАЮТЬ потрапити в рапорт (тобто "include_to_report" - за замовчуванням True) - для
    кожної: {"category_name", "status_filter", "exclude_status"} - готові аргументи для
    build_category_rows (разом з category_config від resolve_category_config).

    Категорії пункту визначаються ДИНАМІЧНО за фактичними ключами categories[point], а
    не захардкодженими назвами: кожна названа категорія отримує status_filter=її назва;
    РІВНО ОДНА категорія пункту (позначена "default": True у своєму конфігу - напр.
    "ЖИТТЄДІЯЛЬНІСТЬ" у пункті 30к, "БД(СЗ)"/"ОБОРОНА" у 70к/100к/170к, залежно від
    того, як САМЕ названо catch-all у ПЕРЕДАНОМУ categories) - це catch-all ("усе
    інше"): status_filter=None, exclude_status=усі НАЗВАНІ категорії пункту (включно з
    тими, що самі "include_to_report": False - їхні дні вже НЕ "усе інше", попри те, що
    не друкуються окремо в самому рапорті). Якщо жодна категорія пункту не позначена
    "default": True - у пункту просто немає catch-all запису в результаті.

    Якщо самого пункту point немає в categories (напр. точку 70 видалено цілком) -
    повертає порожній список: жодна категорія цього пункту НІКУДИ не потрапляє.

    Виняток пункту 100 (_RTGR_CROSS_TIER_SOURCE_CATEGORIES): catch-all пункту 100
    додатково НЕ приймає дні, форсовано позначені "70_РТГр"/"170_РТГр" - для них
    окремий "зайвий" рядок будує rtgr_cross_tier_rows, САМЕ в секції "100_РТГр"
    (див. коментар над _RTGR_CROSS_TIER_SOURCE_CATEGORIES вище)."""
    if point not in categories:
        return []
    point_categories = categories[point]
    catchall_category_name = next(
        (name for name, config in point_categories.items() if name != "general" and isinstance(config, dict) and config.get("default")),
        None,
    )
    named_categories = [
        name for name in point_categories
        if name not in ("general", catchall_category_name) and isinstance(point_categories[name], dict)
    ]

    specs = [
        {"category_name": name, "status_filter": name, "exclude_status": None}
        for name in named_categories if point_categories[name].get("include_to_report", True)
    ]
    if catchall_category_name is not None and point_categories[catchall_category_name].get("include_to_report", True):
        exclude_status = set(named_categories)
        if point == 100:
            # Лише ті з _RTGR_CROSS_TIER_SOURCE_CATEGORIES, що дійсно існують ЯК
            # НАЗВАНА категорія ІНШОГО пункту цього Ж categories (напр. "70_РТГр" у
            # MONEY_REPORT_CATEGORIES[70]) - щоб виняток не "протікав" у синтетичні/
            # тестові набори categories, які цієї бізнес-логіки взагалі не моделюють.
            exclude_status |= {
                name for name in _RTGR_CROSS_TIER_SOURCE_CATEGORIES
                if any(name in other_categories for other_point, other_categories in categories.items() if other_point != point)
            }
        specs.append({"category_name": catchall_category_name, "status_filter": None, "exclude_status": exclude_status})
    return specs


def rtgr_cross_tier_rows(rows_with_data, date_columns, status_lookup, categories, extra_grounds_by_person=None):
    """"Зайвий" рядок секції "100_РТГр" для в/сл, чий день форсовано позначений
    "70_РТГр"/"170_РТГр" (категорії пунктів 70/170), а не буквально "100_РТГр" -
    той самий принцип, що й _COMBINED_TARGET_CELL_VALUES[100] для звичайної "100"
    (хто отримав 70/170, автоматично отримує рядок і в 100-й), але тут - для
    "100_РТГр" конкретно, щоб такі в/сл лишались РАЗОМ з рештою РТГр, а не в
    загальній "100"/"БД(СЗ)" (звідки їх, відповідно, вже виключає
    resolve_reportable_categories - див. _RTGR_CROSS_TIER_SOURCE_CATEGORIES).

    Повертає [] якщо в categories взагалі немає пункту "РТГр_100"/"100_РТГр"
    (напр. COMMANDER_MONEY_REPORT_CATEGORIES, де РТГр-категорій немає)."""
    target_point = rtgr_cross_tier_target_point(categories)
    if target_point is None:
        return []
    specs = resolve_reportable_categories(target_point, categories)
    if not specs:
        return []
    catchall_spec = next((spec for spec in specs if spec["status_filter"] is None), specs[0])
    category_name = catchall_spec["category_name"]
    return build_category_rows(
        rows_with_data, date_columns, _RTGR_CROSS_TIER_CELL_VALUES, status_lookup,
        status_filter=_RTGR_CROSS_TIER_SOURCE_CATEGORIES,
        category_config=resolve_category_config(target_point, category_name, categories),
        category_name=category_name, extra_grounds_by_person=extra_grounds_by_person, categories=categories,
    )


def build_legal_basis_text(dates, category_config, extra_lines=None):
    """Будує текст колонки "Підстава для виплати" для набору дат участі за конфігом
    категорії з constants.MONEY_REPORT_CATEGORIES ({"grounds", "use_brs",
    "use_brs_from_selected_folder", "general"}), у пріоритеті:
    1. (якщо use_brs=True) 'бат'+'посилання_бат'+'посилання_брг' з тижневого
       NUMBER_OF_DOCUMENTS_BRS_EVERY_WEEK;
    1a. (якщо use_brs_from_selected_folder=True) те саме, але зі ЩОДЕННОГО
        NUMBER_OF_DOCUMENTS_BRS_EVERY_DAY (_build_brs_chain_lines_from_selected_folder),
        заповненого лише якщо на питання "Зчитати обрану папку з документами (для
        номерів БАТ / БЗ)?" відповіли "Так" - для категорій, кому підстава: щоденні, а
        не тижневі бойові розпорядження (напр. МЕДИК пункту 100). Якщо відповіли "Ні",
        відповідні записи лишаються порожніми і ця підстава виходить порожньою -
        _log_missing_legal_basis (generate_report_for_get_money.py) тоді повідомляє про
        це окремим повідомленням;
    2. "general" - вже відфільтрований (resolve_category_config) плаский список записів
       constants.MONEY_REPORT_GENERAL_REFERENCES для цієї категорії;
    3. "grounds" - вручну вказані підстави САМЕ цієї категорії, в кінці, поверх усього іншого;
    4. extra_lines - ПЕРСОНАЛЬНІ рядки цієї КОНКРЕТНОЇ людини (не категорії) - напр.
       content.document_content_search.find_person_document_references (пункт 100
       розділу змін - номери документів, де реально згадане ПІБ саме цієї людини)."""
    if not dates:
        return ""

    lines = []
    if category_config.get("use_brs"):
        lines.extend(build_brs_chain_lines(dates))
    if category_config.get("use_brs_from_selected_folder"):
        lines.extend(_build_brs_chain_lines_from_selected_folder(dates))

    lines.extend(_lines_for_period(category_config.get("general", []), dates[0], dates[-1]))
    lines.extend(_lines_for_period(category_config.get("grounds", []), dates[0], dates[-1]))
    if extra_lines:
        lines.extend(extra_lines)

    # Дедуплікація (зі збереженням порядку першої появи): той самий рядок може
    # трапитись двічі - або через випадковий дубль у самому "lines" одного запису
    # constants.py, або коли ДВА різні (перетинаючись за періодом) записи
    # general/grounds містять один і той самий текст. build_brs_chain_lines вже
    # дедуплікує сама (за номером наказу) - тут дедуплікується решта (general/grounds).
    lines = list(dict.fromkeys(lines))

    return "\n".join(lines)


def _matches_filter(value, filter_spec):
    """filter_spec може бути None (немає фільтра), одним значенням, або колекцією
    значень (список/кортеж/множина) - у такому разі перевіряється належність."""
    if isinstance(filter_spec, (list, tuple, set, frozenset)):
        return value in filter_spec
    return value == filter_spec


# "Очк.БЗ" (constants.MONEY_REPORT_CATEGORIES["100_СПЕЦКОНТИНГЕНТ"]) - єдина
# категорія, чиї дні НЕМОЖЛИВО вивести зі сканування комірок дат ОБЛІК.xlsx (як
# решта категорій/пунктів) - для таких людей комірки дат просто не заповнюють.
# Це бізнес-правило (не структура даних), тож, як і _COMBINED_TARGET_CELL_VALUES/
# _POINT_PRIORITY_ORDER вище, задається явно тут, у коді - підтверджено користувачем.
_DISAPPEARANCE_ACCRUAL_CATEGORY = "Очк.БЗ"


def _disappearance_accrual_dates(person_row, date_columns):
    """Дати участі для _DISAPPEARANCE_ACCRUAL_CATEGORY - від дати зникнення
    (oblik_disappearance_date) до ОСТАННЬОЇ дати з date_columns включно (кінець
    обраного місяця генерації), а не лише дні самого date_columns - людина
    рахується СПЕЦКОНТИНГЕНТОМ безперервно від моменту зникнення, тож період
    охоплює й усі попередні місяці (підтверджено користувачем).

    [] (людина не потрапляє в рапорт цією категорією), якщо: дати зникнення
    немає взагалі чи вона порожня; вона в форматі, який to_date не розпізнає
    (обидва - _parsed_disappearance_date); вона ПІЗНІШЕ останньої дати
    date_columns; чи сам date_columns порожній."""
    if not date_columns:
        return []
    start_date = _parsed_disappearance_date(person_row)
    if start_date is None:
        return []

    end = max(date_columns)
    current = datetime(start_date.year, start_date.month, start_date.day)
    if current > end:
        return []

    dates = []
    while current <= end:
        dates.append(current)
        current += timedelta(days=1)
    return dates


def _resolve_matching_dates(person_row, date_columns, target_cell_values, base_status_category, status_filter, exclude_status):
    """Дати ОДНІЄЇ людини, що відповідають одній категорії - той самий фільтр
    (target_cell_values/status_filter/exclude_status, через resolve_day_value_and_category),
    що й build_category_rows (звідки цей код і винесено) - спільна основа й для
    category_dates_by_person нижче (без побудови рядка таблиці)."""
    dates = []
    for col in date_columns:
        day_value, day_category = resolve_day_value_and_category(person_row.get(col), base_status_category)
        if day_value not in target_cell_values:
            continue
        if exclude_status is not None and _matches_filter(day_category, exclude_status):
            continue
        if status_filter is not None and not _matches_filter(day_category, status_filter):
            continue
        dates.append(col)
    return dates


def category_dates_by_person(rows_with_data, date_columns, target_cell_values, status_lookup, status_filter, exclude_status=None, categories=None):
    """Як build_category_rows, але замість готових рядків таблиці (ПЕРІОД/ДНІ/
    ПІДСТАВА) повертає {normalize_name(ПІБ): [дата, ...]} - лише дні, що дійсно
    відповідають цій категорії, без побудови тексту підстави чи рядка взагалі.

    Для випадків, де потрібні САМЕ дати (не готовий текст): content.report_changes -
    дельта точки 30 для "Викласти в новій редакції" і дати участі точок 100/170
    для content.document_content_search.warn_missing_document_coverage (перевірка,
    що на кожен такий день дійсно є документ-підстава).

    НЕ підтримує category_name == _DISAPPEARANCE_ACCRUAL_CATEGORY ("Очк.БЗ") - її
    дати рахуються інакше (_disappearance_accrual_dates); жоден із цих викликачів
    цю категорію не використовує, тож тут навіть немає відповідного параметра."""
    result = {}
    for person_row in rows_with_data:
        base_status_category = resolve_status_category(
            status_lookup.get(normalize_name(person_row.get("ПІБ", ""))), person_row.get("ПІДРОЗДІЛ"), categories,
        )
        dates = _resolve_matching_dates(person_row, date_columns, target_cell_values, base_status_category, status_filter, exclude_status)
        if dates:
            result[normalize_name(person_row.get("ПІБ", ""))] = dates
    return result


def build_category_rows(rows_with_data, date_columns, target_cell_values, status_lookup, status_filter, category_config, exclude_status=None, category_name=None, extra_grounds_by_person=None, categories=None):
    """Формує рядки таблиці для однієї категорії з constants.MONEY_REPORT_CATEGORIES
    (напр. MONEY_REPORT_CATEGORIES[30]["ЗВРез"] чи MONEY_REPORT_CATEGORIES[100]["МЕДИК"]).

    categories - передається напряму в resolve_status_category (те саме джерело, з якого
    викликач узяв category_config/spec - за замовчуванням constants.MONEY_REPORT_CATEGORIES,
    для звіту на командира/ТВО - constants.COMMANDER_MONEY_REPORT_CATEGORIES) - день людини
    інакше міг би НЕ розпізнатись як належний до категорії, яка існує лише в переданому
    наборі, а не в глобальному MONEY_REPORT_CATEGORIES.

    target_cell_values - множина значень комірки ОБЛІК.xlsx, які рахуються як "день участі"
    для цієї категорії: {30} для категорій пункту 1, {100} для більшості категорій пункту 2,
    {30, 100} для медиків - для медиків рахується будь-який робочий день (30 чи 100), не
    рахуються лише дні з відпустками/відрядженнями тощо (ВП, ВД, ШП і подібні нечислові коди).
    status_filter=None -> без фільтра за статусом. Інакше - одна назва категорії ("МЕДИК")
    або колекція назв (наприклад {"МЕДИК", "ЗВРез"} для "усі, крім цих двох" разом з
    exclude_status) - лише ті ДНІ, чия категорія відповідає.
    exclude_status - так само, одне значення чи колекція - які дні НЕ повинні потрапити
    (напр. медики виключаються з пункту "ЖИТТЄДІЯЛЬНІСТЬ", бо їхні дні вже враховані
    єдиним блоком у категорії "МЕДИК" пункту 2).

    Категорія кожного ДНЯ (а не людини загалом) визначається resolve_day_value_and_category:
    для звичайних чисел (30/100) - це базовий статус людини з колонки СТАТУС (як і раніше);
    але якщо в комірці конкретного дня стоїть текст-назва категорії (напр. "РТГр") - саме
    ЦЕЙ день належить цій категорії, незалежно від колонки СТАТУС. Так одна людина може
    потрапити різними днями в різні категорії/пункти (напр. була ЗВРЕЗ, з певної дати -
    БД(СЗ), ще пізніше кілька днів - РТГр), без окремої таблиці періодів.
    category_config - див. build_legal_basis_text.

    Порядок рядків результату - точно як rows_with_data (тобто як в ОБЛІК.xlsx):
    жодного додаткового сортування (напр. за підрозділом) тут немає.

    Штатний командир батальйону (і ТВО на цю посаду) сюди НЕ жорстко зашиті - хто
    саме потрапляє в rows_with_data, вирішує викликач (generate_report_for_get_money.py
    прибирає їх зі свого списку заздалегідь, а generate_report_for_commander_money.py -
    навпаки, будує список САМЕ з них, для окремого рапорту від першої особи).

    extra_grounds_by_person - опційно, {normalize_name(ПІБ): [рядок, ...]} - ПЕРСОНАЛЬНІ
    (не категорійні) додаткові рядки підстави для конкретних людей (передається в
    build_legal_basis_text як extra_lines). Два джерела: content.report_changes
    використовує це для пункту 100 розділу змін (content.document_content_search);
    generate_report_for_get_money._build_combined_section передає сюди
    build_pidstavy_extra_grounds_by_person (колонка "ПІДСТАВИ" з ОБЛІК.xlsx) для
    КОЖНОГО пункту/категорії - обидва джерела просто ДОДАЮТЬ рядок(и) до вже
    зібраної підстави, незалежно одне від одного.

    Виняток: category_name == _DISAPPEARANCE_ACCRUAL_CATEGORY ("Очк.БЗ") - дати
    участі НЕ зі сканування date_columns (для таких людей комірки дат просто не
    заповнюють), а напряму від дати зникнення до останньої дати date_columns
    (_disappearance_accrual_dates) - лише для людей, чий БАЗОВИЙ статус (колонка
    СТАТУС) саме "Очк.БЗ"; підстава й решта полів рядка будуються так само, як
    і для решти категорій."""
    rows = []
    for person_row in rows_with_data:
        base_status_category = resolve_status_category(
            status_lookup.get(normalize_name(person_row.get("ПІБ", ""))), person_row.get("ПІДРОЗДІЛ"), categories,
        )

        if category_name == _DISAPPEARANCE_ACCRUAL_CATEGORY:
            if base_status_category != _DISAPPEARANCE_ACCRUAL_CATEGORY:
                continue
            dates = _disappearance_accrual_dates(person_row, date_columns)
        else:
            dates = _resolve_matching_dates(person_row, date_columns, target_cell_values, base_status_category, status_filter, exclude_status)

        if not dates:
            continue

        period_text, days_count = build_period_text_and_days(dates)
        normalized_pib = normalize_name(person_row.get("ПІБ", ""))
        extra_lines = (extra_grounds_by_person or {}).get(normalized_pib)

        rows.append({
            "ПІДРОЗДІЛ": person_row.get("ПІДРОЗДІЛ", ""),
            "ПОСАДА": person_row.get("ПОСАДА", ""),
            "ЗВАННЯ": person_row.get("ЗВАННЯ", ""),
            "ПІБ": person_row.get("ПІБ", ""),
            "ПЕРІОД": period_text,
            "ДНІ": days_count,
            # Лише для "100_СПЕЦКОНТИНГЕНТ" (exclude_rows_without_disappearance_date
            # нижче/generate_report_for_get_money) - "" для решти пунктів/категорій,
            # де ця колонка взагалі не рендериться, обчислюється однаково для
            # КОЖНОГО рядка (дешево - один прямий доступ до вже наявного person_row),
            # а не лише для category_name-ів "100_СПЕЦКОНТИНГЕНТ", щоб не плутати
            # виклик з тим, ЯКИЙ САМЕ набір category_name належить цьому пункту.
            "ДАТА_ЗНИКНЕННЯ": _disappearance_date_text(person_row),
            "ПІДСТАВА": build_legal_basis_text(dates, category_config, extra_lines=extra_lines),
            # Внутрішні прапорці - НЕ виводяться в саму таблицю (add_category_section
            # явно перелічує лише потрібні для документа поля) - лише для
            # _log_missing_legal_basis, щоб не попереджати про категорії, де порожня
            # підстава - очікувана (див. resolve_category_config/"required_basis"), і щоб
            # для категорій з "use_brs_from_selected_folder" (напр. МЕДИК пункту 100) при
            # порожній підставі показати не загальне попередження, а конкретне повідомлення
            # про те, що обрану папку з документами не було зчитано (чи в ній не було
            # потрібних документів на ці дати).
            "_ПІДСТАВА_ОБОВ'ЯЗКОВА": category_config.get("required_basis", True),
            "_ВИКОРИСТОВУЄ_ОБРАНУ_ПАПКУ": category_config.get("use_brs_from_selected_folder", False),
            "_КАТЕГОРІЯ": category_name,
            # Внутрішній ключ: дати участі для merge_rows_per_person (зливання рядків однієї
            # людини в секції). Прибирається там же - у фінальних рядках секції його немає.
            "_ДАТИ": tuple(dates),
        })

    return rows


# Той самий рядок-літерал, що й content.report_document_reader.SPETSKONTYNGENT_VALUE -
# НЕ імпортується звідти (report_document_reader САМ імпортує normalize_name
# ЗВІДСИ, тож зворотний імпорт створив би циклічну залежність), тому дублюється
# тут одним константним рядком, а не рядковим літералом у кожному місці нижче.
_SPETSKONTYNGENT_POINT = "100_СПЕЦКОНТИНГЕНТ"


def exclude_rows_without_disappearance_date(rows, point, exclusions=None):
    """Для point == _SPETSKONTYNGENT_POINT - прибирає з rows кожного, чия
    "ДАТА_ЗНИКНЕННЯ" порожня (build_category_rows уже проставила її з
    ОБЛІК.xlsx для КОЖНОГО рядка САМЕ цього пункту, незалежно від того, з якої
    саме category_name він прийшов - "полон"/"безвісті"/"інд"/"Очк.БЗ"), з
    попередженням у термінал про кожного виключеного - підтверджено
    користувачем: без задокументованої дати (ОБЛІК.xlsx, аркуш "Табель",
    колонка "ДАТА В СТАТУС СПЕЦКОНТИНГЕНТУ"/"ДАТА ЗНИКНЕННЯ") людина в цю
    таблицю не потрапляє взагалі.

    Живе тут (не в generators/generate_report_for_get_money.py), бо
    "100_СПЕЦКОНТИНГЕНТ" може з'явитись і в ЗВИЧАЙНОМУ рапорті поточного
    місяця (generate_report_for_get_money._build_categories), і в
    РЕТРОАКТИВНИХ додаваннях за попередні місяці
    (content.report_changes._basis_appeared_extra_points_for_month, теж
    будує рядки через build_category_rows) - ОБИДВА викликачі мають
    застосовувати цю саму перевірку, тож вона - тут, в ОДНОМУ спільному
    місці, а не дублюється в кожному з них.

    Пункти ПОЗА _SPETSKONTYNGENT_POINT - rows повертається БЕЗ ЖОДНОЇ зміни.

    exclusions - money_report_helpers.record_exclusion, опційний збір для
    окремого .xlsx "хто не потрапив у рапорт - причина"; передається лише зі
    звичайного шляху помісячного рапорту (_build_categories), не з
    content.report_changes.py (ретроактивний шлях)."""
    if point != _SPETSKONTYNGENT_POINT:
        return rows
    kept_rows, excluded_rows = [], []
    for row in rows:
        (kept_rows if row.get("ДАТА_ЗНИКНЕННЯ") else excluded_rows).append(row)
    for row in excluded_rows:
        print_yellow(f"⚠ Немає ДАТА В СТАТУС СПЕЦКОНТИНГЕНТУ для {row['ПІБ']} - виключено з рапорту.")
        record_exclusion(exclusions, row, "Немає ДАТА В СТАТУС СПЕЦКОНТИНГЕНТУ", point=str(point), period=row.get("ПЕРІОД", ""))
    return kept_rows
