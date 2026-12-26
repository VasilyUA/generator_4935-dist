import math
import os
import re
from datetime import datetime

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches

from constants import (
    OUTPUT_DIR,
    MONEY_REPORT_STATIC,
    SHORT_UNIT_BATTALION,
    HIGHER_COMMANDER_TITLE,
    MONEY_REPORT_CATEGORIES,
    REPORT_APPROVALS,
    MONTH,
    YEAR,
)
from utils.logging_utils import ProgressBar, print_green, print_yellow
from formatting.docx_utils import (
    set_margins,
    add_page_number_header,
    add_paragraph_with_style,
    add_blank_paragraphs,
    add_signature_block,
    create_table,
    save_docx_safely,
)
from content.br_helpers import find_higher_commander
from content.money_report_helpers import (
    month_nominative_upper,
    month_genitive_lower,
    normalize_name,
    get_date_columns,
    build_category_rows,
    build_pidstavy_extra_grounds_by_person,
    resolve_category_config,
    resolve_reportable_categories,
    rtgr_cross_tier_rows,
    exclude_rows_without_disappearance_date,
    merge_rows_per_person,
    _merge_preserving_file_order,
    _exclude_by_excluded_day_value,
    _blank_days_from_first_prvdvch,
    _exclude_szch_whole_month,
    _blank_not_paid_days_confirmed_elsewhere,
    _blank_non_szch_days_for_szch_started_this_month,
    warn_zaduv_only_in_previous_month,
    with_reference_day,
    _exclude_commander_and_tvo,
    _ordered_points,
    _COMBINED_TARGET_CELL_VALUES,
    rtgr_cross_tier_target_point,
    basis_source_for_point,
    record_exclusion,
    record_month_long_status_exclusions,
    record_uncovered_day_exclusions,
)
from content.report_changes import build_changes_entries
from content.report_document_reader import SPETSKONTYNGENT_VALUE
from generators.word_finalize import FINALIZE_WEIGHT, REPORT_SHEETS_MARKER, finalize_report_sheet_count
from generators.report_approvals import add_approvals_page

STATIK = MONEY_REPORT_STATIC

# Смуга прогресу генерації рапорту (ProgressBar) - частки кроків, орієнтовно в
# секундах (заміряно на рапорті в ~130 сторінок): розбір ОБЛІК.xlsx по пунктах,
# таблиці пунктів (ділиться між пунктами за кількістю рядків), збереження,
# Word рахує сторінки (FINALIZE_WEIGHT - найдовше), файл виключень.
_PREPARE_WEIGHT = 2.0
_RENDER_WEIGHT = 6.0
_SAVE_WEIGHT = 0.5
_LOG_WEIGHT = 0.5
REPORT_PROGRESS_TOTAL = _PREPARE_WEIGHT + _RENDER_WEIGHT + _SAVE_WEIGHT + FINALIZE_WEIGHT + _LOG_WEIGHT


def report_progress(label):
    """ProgressBar генерації одного рапорту: "Рапорт на особовий склад: [###---] 40%"."""
    return ProgressBar(f"{label}: ", REPORT_PROGRESS_TOTAL)


def render_weights(row_counts):
    """Частки _RENDER_WEIGHT на кожен розділ рапорту - за кількістю рядків його
    таблиці (+1 на заголовок): велика таблиця пишеться довше."""
    units = [count + 1 for count in row_counts]
    total = sum(units)
    return [_RENDER_WEIGHT * unit / total for unit in units] if total else []

TABLE_HEADERS = ["№", "Посада", "Військове звання", "Прізвище, ім'я, по батькові", "Період участі", "Кількість днів", "Підстава для виплати"]
NOT_PAID_TABLE_HEADERS = TABLE_HEADERS[:-1] + ["Підстава для не виплати"]
TABLE_WIDTHS_CM = [0.75, 2.36, 1.67, 2.85, 2.0, 0.5, 7.00]

# "100_СПЕЦКОНТИНГЕНТ" (полон/зниклі безвісти/заручники) - ЄДИНИЙ пункт, чия
# таблиця має ІНШИЙ набір колонок замість "Період участі"/"Кількість днів":
# "Дата зникнення" (з ОБЛІК.xlsx, content.money_report_helpers.exclude_rows_
# without_disappearance_date) і "Період виплати" (сам ПЕРІОД, як завжди) -
# підтверджено користувачем; той самий формат, що вже читає (за назвою
# заголовка колонки, не фіксованою позицією) content.report_document_reader.
# Ширини 5-ї/6-ї колонок (на відміну від решти) НЕ ті самі, що в
# TABLE_WIDTHS_CM: "Дата зникнення" - коротка (ДД.ММ.РРРР), а "Період
# виплати" - повний діапазон (ДД.ММ.РРРР-ДД.ММ.РРРР, як звичайний "Період
# участі") - тож саме вона отримує ширшу колонку, а не навпаки, як було б
# при простому перейменуванні заголовків без зміни ширин.
SPETSKONTYNGENT_TABLE_HEADERS = TABLE_HEADERS[:4] + ["Дата зникнення", "Період виплати", "Примітка (підстави)"]
SPETSKONTYNGENT_TABLE_WIDTHS_CM = TABLE_WIDTHS_CM[:4] + [0.85, 1.65] + TABLE_WIDTHS_CM[6:]
BASIS_COLUMN_INDEX = 6
_TABLE_FONT_SIZE_PT = 10  # кегль тексту в табличках рапорту - ЗАВЖДИ, без стискання (підтверджено користувачем)


# Оцінка висоти рядка таблиці - python-docx не має рушія розмітки (реальне перенесення
# слів визначає лише Word під час відкриття файлу), тож нижче - наближені емпіричні
# коефіцієнти для Times New Roman, а не точний розрахунок.
_CM_PER_PT = 2.54 / 72
_CELL_MARGIN_H_CM = 0  # внутрішній лівий+правий відступ комірки (create_table викликається з cell_margin_cm=0)
_CELL_MARGIN_V_CM = 0  # внутрішній верхній+нижній відступ комірки (create_table викликається з cell_margin_cm=0)
_AVG_CHAR_WIDTH_FACTOR = 0.52  # середня ширина символу відносно кегля (Times New Roman, кирилиця)
_LINE_HEIGHT_FACTOR = 1.15  # висота рядка відносно кегля при одинарному міжрядковому інтервалі


def _estimate_row_height_cm(row_values, widths_cm, font_size_pt):
    """Наближено оцінює висоту (см) рядка таблиці з переданими значеннями колонок -
    бере найвищу з комірок (те саме робить і сам Word, бо висота рядка = висота
    найвищої комірки в ньому)."""
    char_width_cm = font_size_pt * _CM_PER_PT * _AVG_CHAR_WIDTH_FACTOR
    line_height_cm = font_size_pt * _CM_PER_PT * _LINE_HEIGHT_FACTOR

    max_lines = 1
    for value, width_cm in zip(row_values, widths_cm):
        usable_width_cm = max(width_cm - 2 * _CELL_MARGIN_H_CM, char_width_cm)
        cell_lines = sum(
            max(1, math.ceil(len(segment) * char_width_cm / usable_width_cm)) if segment else 1
            for segment in str(value).split("\n")
        )
        max_lines = max(max_lines, cell_lines)

    return max_lines * line_height_cm + 2 * _CELL_MARGIN_V_CM


def _usable_page_height_cm(doc):
    # section.page_height - section.top_margin - ... повертає ЗВИЧАЙНИЙ int (в EMU) - Length
    # не перевизначає арифметичні оператори, тож віднімати треба вже готові .cm-значення.
    section = doc.sections[0]
    return section.page_height.cm - section.top_margin.cm - section.bottom_margin.cm


def _usable_text_width_cm(doc):
    """Ширина (см) тексту НЕ в таблиці (звичайного абзацу на всю сторінку) -
    ширина сторінки мінус лівий+правий відступи."""
    section = doc.sections[0]
    return section.page_width.cm - section.left_margin.cm - section.right_margin.cm


def _estimate_paragraph_height_cm(text, font_size_pt, usable_width_cm):
    """Оцінка висоти (см) звичайного (не табличного) абзацу на всю ширину
    сторінки - та сама логіка переносу рядків, що й для комірки таблиці
    (_estimate_row_height_cm), лише з однією "колонкою" на всю ширину тексту."""
    return _estimate_row_height_cm([text], [usable_width_cm], font_size_pt)


HEADER_ROW_HEIGHT_CM = 2.35  # той самий header_row_height_cm, що передається в create_table
_HEADING_FONT_SIZE_PT = 13.5  # кегль заголовків пунктів (секцій) - передається в add_paragraph_with_style

# Запас на неточність оцінки висоти (python-docx не має рушія розмітки, тож реальна
# висота в Word може трохи відрізнятись від оціненої) - для рішення про заповнення
# сторінки рахуємо, що на ній є трохи менше місця, ніж є насправді.
_PAGE_FIT_SAFETY_MARGIN = 0.90


def _row_height_cm(row, font_size_pt, use_disappearance_date=False):
    """Висота (см) одного рядка таблиці - висота найвищої з його комірок (так
    само, як рахує сам Word). use_disappearance_date=True (таблиця
    "100_СПЕЦКОНТИНГЕНТ") - "Дата зникнення"/"Період" замість "Період"/"Дні",
    із ШИРИНАМИ SPETSKONTYNGENT_TABLE_WIDTHS_CM (інакше оцінка висоти рахувала
    б перенесення тексту за ЧУЖИМИ, звичайними ширинами колонок)."""
    if use_disappearance_date:
        values = [row["ПОСАДА"], row["ЗВАННЯ"], row["ПІБ"], row["ДАТА_ЗНИКНЕННЯ"], row["ПЕРІОД"], row["ПІДСТАВА"]]
        widths_cm = SPETSKONTYNGENT_TABLE_WIDTHS_CM[1:]
    else:
        values = [row["ПОСАДА"], row["ЗВАННЯ"], row["ПІБ"], row["ПЕРІОД"], str(row["ДНІ"]), row["ПІДСТАВА"]]
        widths_cm = TABLE_WIDTHS_CM[1:]
    return _estimate_row_height_cm(values, widths_cm, font_size_pt)


def _place_rows_for_page_fill(rows, usable_height_cm, initial_used_cm, font_size_pt, use_disappearance_date=False):
    """Розставляє рядки по (симульованих) сторінках так, щоб порожнього місця не
    лишалось без потреби: якщо наступний за порядком рядок не влазить у залишок
    сторінки, а десь далі є менший, що влазить - саме він підставляється замість
    нього (найщільніше заповнює залишок) - природний порядок (як у файлі
    ОБЛІК.xlsx) зберігається завжди, коли й так усе влазить, переставляються лише
    рядки, потрібні саме для того, щоб забрати порожнечу. Кегль ЗАВЖДИ лишається
    font_size_pt - жодного стискання шрифту (підтверджено користувачем: у
    табличках рапорту й "змін в наказі" шрифт має бути рівно 10, без винятків);
    рядок, що не влазить навіть на щойно почату чисту сторінку, просто йде на неї
    як є - Word сам розіб'є таку таблицю на кілька сторінок природним чином.

    Повертає (список рядків у фінальному порядку таблиці, скільки см ОСТАННЬОЇ
    (симульованої) сторінки зайнято після розміщення всіх рядків) - друге
    значення передається як initial_used_cm ДЛЯ НАСТУПНОГО пункту (70к/100к/170к
    і т.д. в реальному документі часто продовжуються на тій самій фізичній
    сторінці, де закінчився попередній пункт, а не завжди починаються з чистої)."""
    remaining = list(rows)
    heights = [_row_height_cm(row, font_size_pt, use_disappearance_date) for row in remaining]
    placements = []
    page_used_cm = initial_used_cm
    just_reset = False

    while remaining:
        remaining_space_cm = usable_height_cm - page_used_cm
        candidates = [idx for idx, h in enumerate(heights) if h <= remaining_space_cm]

        if heights[0] <= remaining_space_cm:
            chosen = 0
        elif candidates:
            chosen = max(candidates, key=lambda idx: heights[idx])
        elif not just_reset:
            # Жоден рядок не влазить у залишок цієї сторінки - переходимо на
            # нову (чисту) і пробуємо ще раз саме з неї.
            page_used_cm = 0.0
            just_reset = True
            continue
        else:
            # Навіть на щойно почату чисту сторінку перший за порядком рядок не
            # влазить (величезна підстава) - розміщуємо як є, він природно
            # розтягнеться на кілька сторінок.
            chosen = 0

        just_reset = False
        row = remaining.pop(chosen)
        height_cm = heights.pop(chosen)
        placements.append(row)
        page_used_cm += height_cm

    return placements, page_used_cm


def _center_basis_column(table):
    """Текст у колонці "Підстава для виплати" (BASIS_COLUMN_INDEX) - по центру
    комірки, і горизонтально, і вертикально (вертикальне центрування вже є в
    усіх комірках з create_table(..., cell_alignment=WD_ALIGN_PARAGRAPH.CENTER) -
    тут лише горизонтальне, явно, для цієї колонки)."""
    for row in table.rows:
        for paragraph in row.cells[BASIS_COLUMN_INDEX].paragraphs:
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER


def _build_combined_section(rows_with_data, date_columns, status_lookup, point, target_cell_values, categories=None, extra_grounds_by_person=None):
    """Будує рядки для одного пункту: категорії categories[point] (за замовчуванням -
    constants.MONEY_REPORT_CATEGORIES; звіт на командира/ТВО передає
    constants.COMMANDER_MONEY_REPORT_CATEGORIES) і порядок їх обходу визначає
    resolve_reportable_categories (content/money_report_helpers.py) - див. її docstring
    щодо named-категорій/catch-all/"include_to_report". Рядки з усіх категорій
    об'єднуються через _merge_preserving_file_order - порядок точно як в ОБЛІК.xlsx,
    а не згруповано по категоріях.

    target_cell_values - які значення комірки ОБЛІК.xlsx рахуються як "день участі"
    для ЦЬОГО виклику - зазвичай {point}, але для самого пункту 100 свідомо ширше
    ({70, 100, 170}), щоб дні 70/170 категорій (catch-all чи "70_РТГр"/"170_РТГр")
    також потрапляли додатковим рядком у 100_SECTION (з підставою САМЕ пункту
    100, а не 70/170) - так само, як для пункту 100 і зараз.

    extra_grounds_by_person - див. build_category_rows; тут - build_pidstavy_extra_grounds_by_person
    (колонка "ПІДСТАВИ"), передається В КОЖНУ категорію КОЖНОГО пункту однаково."""
    if categories is None:
        categories = MONEY_REPORT_CATEGORIES
    specs = resolve_reportable_categories(point, categories)
    rows_lists = [
        build_category_rows(
            rows_with_data, date_columns, target_cell_values, status_lookup,
            status_filter=spec["status_filter"], category_config=resolve_category_config(point, spec["category_name"], categories),
            exclude_status=spec["exclude_status"], category_name=spec["category_name"],
            extra_grounds_by_person=extra_grounds_by_person, categories=categories,
        )
        for spec in specs
    ]
    return _merge_preserving_file_order(rows_with_data, *rows_lists)


# Точка, що завжди присутня в результаті першою, навіть порожня - історична конвенція
# документа (перший пункт рапорту показаний завжди, незалежно від того, чи є рядки).
_ALWAYS_PRESENT_POINT = 30

# Псевдо-пункт "Не виплачувати додаткову винагороду..." (наказ МО України №260 від
# 07.06.2023, п.14 розд. ХХХІV) - звичайний пункт MONEY_REPORT_CATEGORIES/
# COMMANDER_MONEY_REPORT_CATEGORIES (constants.py), з категоріями "СЗЧ"/"Задув."
# (той самий формат, що й у решти пунктів) - будується ТІЄЮ САМОЮ логікою
# (_build_combined_section/build_category_rows), нічим не відрізняючись від,
# напр., "100_ШП". Використовується тут лише для РЕНДЕРИНГУ - цей пункт має
# з'являтись ОДРАЗУ ПІСЛЯ звичайних пунктів ОБРАНОГО місяця, ПЕРЕД "Прошу
# внести зміни..." (обраний місяць - у пріоритеті, підтверджено користувачем;
# раніше рендерився В САМОМУ КІНЦІ документа, ПІСЛЯ ВСІХ місяців "Прошу внести
# зміни...", через що виглядав як частина ЦИХ попередніх місяців), тож
# витягується з categories_list окремо (process_generate_report_for_get_money/
# generate_report_for_commander_money.py), а не рендериться в загальному циклі.
_NOT_PAID_POINT = "NOT_PAID"

# basis_required_points(categories) (content.money_report_helpers) - пункти, де
# категорія задала "column_basis_from_tracking" із required_basis=True (напр.
# "100_СПЕЦКОНТИНГЕНТ"/"100_БПШП"), тож порожня ВЛАСНА колонка ОБЛІК.xlsx
# (build_pidstavy_extra_grounds_by_person) виключає людину з рапорту ЦІЛКОМ (а не
# лишає рядок із порожньою "Підстава для виплати", як для решти пунктів) -
# підтверджено користувачем: без задокументованої підстави (наказу про визнання
# зниклим безвісти/полоненим тощо) людина в цю секцію не потрапляє взагалі, але
# сам факт виключення (і за кого саме) друкується в термінал - див.
# _build_categories. Живе в content.money_report_helpers (не тут), бо
# content.report_changes теж потребує цей самий набір пунктів (ретроактивне
# додавання, коли підстава з'явилась лише в actual-файлі), а не може імпортувати
# звідси (циклічний імпорт - цей модуль сам імпортує build_changes_entries звідти).


def _build_categories(rows_with_data, date_columns, status_lookup, categories=None, exclusions=None):
    """Повертає впорядкований список (шаблон, рядки) лише для непорожніх пунктів, у
    ФІКСОВАНОМУ пріоритеті (_ordered_points, content/money_report_helpers.py) - 30,
    100, 70, 170, 10 (а не за зростанням номера точки) - відсутній пункт просто
    пропускається, наступний за пріоритетом підіймається вище.

    categories - джерело підстав (за замовчуванням - constants.MONEY_REPORT_CATEGORIES
    для головного рапорту; звіт на командира/ТВО передає окремий, незалежно редагований
    constants.COMMANDER_MONEY_REPORT_CATEGORIES з тією ж структурою).

    ПОВНІСТЮ ДИНАМІЧНО, за фактичними ключами categories - які саме точки існують, набір
    названих категорій усередині кожної (і яка з них catch-all, за "default"), і сам
    номер точки (повертається як РЯДОК - шукається в STATIK["SECTIONS"]/["COMMANDER_SECTIONS"]
    у _add_category_section) - усе вираховується із самого словника, а НЕ захардкоджено.
    Щоб додати ЗОВСІМ НОВУ точку (напр. "50") - досить дописати MONEY_REPORT_CATEGORIES[50]
    (за тим самим зразком, що й інші точки) і ключ "50" у
    data_statik_report_for_get_additional_money.SECTIONS у resources/data.json (за потреби -
    і в .COMMANDER_SECTIONS для рапорту на командира) - жодних змін коду; вона просто
    з'явиться в результаті ПІСЛЯ п'яти пріоритетних точок (за зростанням номера).

    Кожен день рахується НЕЗАЛЕЖНО (як і завжди) - людина може мати 10-дні одного
    дня й 100-дні іншого в тому самому місяці, і потрапить рядком в ОБИДВІ секції
    (10 і 100) одночасно, без жодного взаємовиключення між пунктами. Але ВСЕРЕДИНІ однієї
    секції рядки однієї людини зливаються в один (merge_rows_per_person): дні й період -
    об'єднання її днів, підстави - без повторів. "NOT_PAID"/
    "СЗЧ" - так само: день СЗЧ рахується ЛИШЕ в "NOT_PAID", решта днів людини й
    далі рахуються за своїми звичайними категоріями як завжди.

    КОЖЕН пункт бере свою "Підстава для виплати" ЛИШЕ зі СВОЄЇ "column_basis_from_tracking"
    (basis_source_for_point) - build_pidstavy_extra_grounds_by_person викликається ОКРЕМО
    для кожного пункту з ЙОГО basis_names. Жодна категорія пункту не задала
    "column_basis_from_tracking" (усі None) - basis_names порожній, extra_grounds_by_person
    теж вийде порожнім словником: підстава для таких пунктів складається ЛИШЕ з
    "grounds"/БР, жодна колонка ОБЛІК.xlsx не читається (рішення користувача - раніше тут
    була спільна "загальна" колонка для всіх таких пунктів, її прибрано). Пункти з ВЛАСНОЮ
    колонкою ("100_СПЕЦКОНТИНГЕНТ"/"100_ВПБП"/"100_БПШП"/пункт 10 тощо) - підтверджено
    користувачем: раніше кілька з них помилково ділили ОДНУ спільну "ПІДСТАВИ", тепер -
    кожен свою, незалежно від інших.

    Винятки, що потребують коду (бо це бізнес-правила, а не структура даних) -
    _COMBINED_TARGET_CELL_VALUES (див. docstring-коментар вище); _ALWAYS_PRESENT_POINT
    (30) завжди в результаті першим, навіть порожній; пункти з required_basis=True
    у своїй column_basis_from_tracking ("100_СПЕЦКОНТИНГЕНТ", "100_БПШП", "100_ВПБП") -
    людина без непорожньої ВЛАСНОЇ підстави виключається з цього пункту цілком, з
    попередженням у термінал про кожного виключеного; пункти з required_basis=False
    (пункт 10) - ТА САМА ідея "власна колонка", АЛЕ БЕЗ виключення - порожня
    "ПІДСТАВИ 10К" для пункту 10 ОЧІКУВАНА, тож людина лишається в рапорті як завжди,
    просто без доданого рядка підстави - підтверджено користувачем;
    rtgr_cross_tier_rows -
    "зайвий" рядок пункту "100_РТГр" для в/сл, чий день форсовано позначений
    "70_РТГр"/"170_РТГр" (пункти 70/170), а не буквально "100_РТГр" - лишається
    РАЗОМ з рештою РТГр, а не в загальній "100" (content/money_report_helpers.py,
    _RTGR_CROSS_TIER_SOURCE_CATEGORIES).

    exclusions - money_report_helpers.record_exclusion, опційний збір для
    окремого .xlsx "хто не потрапив у рапорт - причина" (підтверджено
    користувачем): кожне required_basis-виключення ЦЬОГО пункту й кожне
    виключення без ДАТА В СТАТУС СПЕЦКОНТИНГЕНТУ (exclude_rows_without_disappearance_date)
    додає СВІЙ рядок - та сама людина технічно МОЖЕ лишитись у рапорті через
    ІНШИЙ пункт, лог однаково фіксує ЦЕЙ конкретний пункт/причину окремо."""
    if categories is None:
        categories = MONEY_REPORT_CATEGORIES

    categories_list = []
    for point in _ordered_points(categories):
        target_cell_values = _COMBINED_TARGET_CELL_VALUES.get(point, {point})
        # Звідки підстава пункту - за полем "column_basis_from_tracking" його категорій
        # (basis_source_for_point): жодна категорія пункту не задала його (усі None) -
        # basis_names порожній, extra_grounds_by_person теж вийде порожнім, нічого не
        # додається нікому; required_basis=True - власна колонка з виключенням людини
        # без неї; required_basis=False (напр. пункт 10) - власна колонка БЕЗ
        # виключення: порожня клітинка нічого не додає до "Підстава для виплати".
        basis_kind, basis_names = basis_source_for_point(point, categories)
        extra_grounds_by_person = build_pidstavy_extra_grounds_by_person(rows_with_data, basis_names)
        rows = _build_combined_section(
            rows_with_data, date_columns, status_lookup, point, target_cell_values,
            categories=categories, extra_grounds_by_person=extra_grounds_by_person,
        )
        if point == rtgr_cross_tier_target_point(categories):
            cross_tier_rows = rtgr_cross_tier_rows(
                rows_with_data, date_columns, status_lookup, categories, extra_grounds_by_person,
            )
            rows = _merge_preserving_file_order(rows_with_data, rows, cross_tier_rows)
        # Одна людина - один рядок у секції (merge_rows_per_person): дні з різних категорій
        # того самого пункту (напр. "170_РТГр" через cross-tier і "100_РТГр") зливаються.
        rows = merge_rows_per_person(rows)
        if basis_kind == "basis":
            kept_rows, excluded_rows = [], []
            for row in rows:
                (kept_rows if normalize_name(row["ПІБ"]) in extra_grounds_by_person else excluded_rows).append(row)
            rows = kept_rows
            for row in excluded_rows:
                # Без рядка в терміналі на кожну людину (рішення користувача) - усі вони
                # з причиною в .xlsx "не потрапили в рапорт" (_write_excluded_people_log).
                record_exclusion(exclusions, row, f"Немає підстави для {point}", point=str(point), period=row.get("ПЕРІОД", ""))
        # "100_СПЕЦКОНТИНГЕНТ" - ДОДАТКОВО (незалежно від наявності підстави
        # вище) вимагає "ДАТА В СТАТУС СПЕЦКОНТИНГЕНТУ"/"ДАТА ЗНИКНЕННЯ" з
        # ОБЛІК.xlsx для КОЖНОГО рядка - exclude_rows_without_disappearance_date
        # (content.money_report_helpers) сама пропускає решту пунктів без змін.
        rows = exclude_rows_without_disappearance_date(rows, point, exclusions=exclusions)

        if rows or point == _ALWAYS_PRESENT_POINT:
            categories_list.append((str(point), rows))

    return categories_list


def _add_intro(doc, month_int):
    add_paragraph_with_style(doc, STATIK["HIGH_COMMANDER"], alignment=WD_ALIGN_PARAGRAPH.RIGHT)
    add_blank_paragraphs(doc, 3)
    add_paragraph_with_style(doc, STATIK["REPORT_TITLE"], alignment=WD_ALIGN_PARAGRAPH.CENTER)
    add_blank_paragraphs(doc, 2)
    add_paragraph_with_style(doc, STATIK["START_SECTION"], first_line_indent=34)
    add_paragraph_with_style(
        doc,
        STATIK["SECTION_INFORMATION"].format(month=month_nominative_upper(month_int), year=YEAR),
        first_line_indent=34,
    )
    add_blank_paragraphs(doc, 1)


def _add_changes_only_intro(doc):
    """Вступ окремого документа "Поправки в наказ..." (RUN_MODE_CHANGES_ONLY) - той
    самий адресат+заголовок, що й у звичайному рапорті (_add_intro), але без
    START_SECTION/SECTION_INFORMATION: той текст описує звичайний облік ПОТОЧНОГО
    місяця, що тут не застосовне - документ одразу переходить до пунктів
    "Прошу внести зміни..." (_add_changes_sections)."""
    add_paragraph_with_style(doc, STATIK["HIGH_COMMANDER"], alignment=WD_ALIGN_PARAGRAPH.RIGHT)
    add_blank_paragraphs(doc, 3)
    add_paragraph_with_style(doc, STATIK["REPORT_TITLE"], alignment=WD_ALIGN_PARAGRAPH.CENTER)
    add_blank_paragraphs(doc, 2)


_MONEY_AMOUNT_RE = re.compile(r"\d[\d\s]*\d\s*грн\.\s*\d+\s*коп\.")


def _bold_money_amounts(text):
    """Сума виплати (напр. "50 000 грн. 00 коп.") у заголовку пункту - жирним,
    для БУДЬ-ЯКОГО пункту (регулярний вираз за форматом суми, а не хардкод по
    номеру точки) - щоб нова точка (напр. майбутня 50) отримувала це форматування
    автоматично, без змін коду, як і решта "нульових змін коду" гарантій цього
    модуля. Текст без суми (напр. підпункти розділу змін) - порожній список,
    add_paragraph_with_style тоді просто не виділяє нічого."""
    return _MONEY_AMOUNT_RE.findall(text)


def _add_heading_and_table_section(
    doc, heading_text, rows, carried_over_cm, headers=TABLE_HEADERS, widths_cm=TABLE_WIDTHS_CM, use_disappearance_date=False,
):
    """Заголовок пункту (вже готовим текстом - "{номер}. {текст}" для звичайних
    пунктів рапорту, чи "{номер}.{підномер} {текст}" для підпунктів "Прошу внести
    зміни..." - див. _add_category_section/_add_changes_subsection) + таблиця з
    rows, з тим самим заповненням сторінок, що й для звичайних пунктів - щоб
    новий розділ "зміни за попередні місяці" виглядав так само, як решта
    документа.

    headers/widths_cm - заголовки/ширини колонок таблиці (за замовчуванням -
    TABLE_HEADERS/TABLE_WIDTHS_CM); _add_category_section передає
    NOT_PAID_TABLE_HEADERS для _NOT_PAID_POINT (та сама структура, лише інша
    остання колонка - "Підстава для не виплати", а не "для виплати"), чи
    SPETSKONTYNGENT_TABLE_HEADERS/_WIDTHS_CM для "100_СПЕЦКОНТИНГЕНТ".

    use_disappearance_date - таблиця "100_СПЕЦКОНТИНГЕНТ": "Дата зникнення"/
    "Період" у 5-й/6-й колонці замість "Період"/"Дні" (той самий зсув, що вже
    очікує content.report_document_reader._detect_columns при ЧИТАННІ готового
    рапорту) - підтверджено користувачем.

    carried_over_cm - скільки см ПОТОЧНОЇ (симульованої) сторінки вже зайнято
    ДО цього пункту (з попереднього пункту чи вступу) - у реальному документі
    пункт 2/3/4 здебільшого продовжується на тій самій фізичній сторінці, де
    закінчився попередній, а не завжди починається з чистої. Без цього
    заповнення "з нуля" для об'єднання/переупорядкування вважало б, що на
    сторінці лишається значно більше вільного місця, ніж є насправді - і
    залишок реальної сторінки (під довгим заголовком пункту) лишався б порожнім.

    Повертає, скільки см ОСТАННЬОЇ сторінки зайнято після цього пункту (разом з
    порожнім абзацом після таблиці) - для передачі як carried_over_cm наступному."""
    add_paragraph_with_style(
        doc, heading_text, first_line_indent=34, heading_level=1, font_size=_HEADING_FONT_SIZE_PT,
        bold=_bold_money_amounts(heading_text),
    )

    usable_height_cm = _usable_page_height_cm(doc) * _PAGE_FIT_SAFETY_MARGIN
    usable_width_cm = _usable_text_width_cm(doc)
    heading_height_cm = _estimate_paragraph_height_cm(heading_text, _HEADING_FONT_SIZE_PT, usable_width_cm)
    initial_used_cm = carried_over_cm + heading_height_cm + HEADER_ROW_HEIGHT_CM

    rows, final_page_used_cm = _place_rows_for_page_fill(
        rows, usable_height_cm, initial_used_cm, font_size_pt=_TABLE_FONT_SIZE_PT, use_disappearance_date=use_disappearance_date,
    )

    # Колонка 0 ("№") - "" (ігнорується create_table(..., auto_number_column_index=0):
    # номер малює сам Word, автонумерованим списком, а не цей рядок - підтверджено
    # користувачем: ручне видалення в/сл просто з Word мало б само зсувати номери
    # решти, що неможливо для звичайного тексту "1"/"2"/...).
    if use_disappearance_date:
        data_rows = [
            ["", row["ПОСАДА"], row["ЗВАННЯ"], row["ПІБ"], row["ДАТА_ЗНИКНЕННЯ"], row["ПЕРІОД"], row["ПІДСТАВА"]]
            for row in rows
        ]
    else:
        data_rows = [
            ["", row["ПОСАДА"], row["ЗВАННЯ"], row["ПІБ"], row["ПЕРІОД"], str(row["ДНІ"]), row["ПІДСТАВА"]]
            for row in rows
        ]
    # Ширини колонок масштабуються так, щоб таблиця РІВНО заповнювала всю
    # ширину сторінки між полями (ні більше, ні менше) - widths_cm задає
    # лише СПІВВІДНОШЕННЯ між колонками, а не абсолютні см.
    width_scale = usable_width_cm / sum(widths_cm)
    scaled_widths_cm = [w * width_scale for w in widths_cm]
    create_table(
        doc, headers=headers, data_rows=data_rows, widths_cm=scaled_widths_cm, font_size=_TABLE_FONT_SIZE_PT,
        cell_alignment=WD_ALIGN_PARAGRAPH.CENTER, rotated_header_indices={5}, header_row_height_cm=HEADER_ROW_HEIGHT_CM,
        header_bold=False, body_first_line_bold=False, body_italic_first_cell=False, cell_margin_cm=0,
        auto_number_column_index=0,
    )
    _center_basis_column(doc.tables[-1])
    add_blank_paragraphs(doc, 1)

    blank_paragraph_height_cm = _estimate_paragraph_height_cm("", _HEADING_FONT_SIZE_PT, usable_width_cm)
    return final_page_used_cm + blank_paragraph_height_cm


def _table_kwargs_for_point(template_key):
    """headers/widths_cm/use_disappearance_date для _add_category_section -
    SPETSKONTYNGENT_TABLE_* + use_disappearance_date=True для
    template_key == SPETSKONTYNGENT_VALUE (усі місця, де може з'явитись
    "100_СПЕЦКОНТИНГЕНТ" - звичайний пункт поточного місяця в головному циклі
    process_generate_report_for_get_money І ретроактивні додавання за
    попередні місяці, _add_extra_point_sections - обидва просто викликають
    цю функцію, замість дублювати ту саму перевірку двічі), {} (тобто
    типові TABLE_HEADERS/TABLE_WIDTHS_CM/use_disappearance_date=False,
    _add_category_section сама їх підставить) для решти пунктів."""
    if str(template_key) != SPETSKONTYNGENT_VALUE:
        return {}
    return {
        "headers": SPETSKONTYNGENT_TABLE_HEADERS,
        "widths_cm": SPETSKONTYNGENT_TABLE_WIDTHS_CM,
        "use_disappearance_date": True,
    }


def _amount_text_for_point(template_key):
    """"30 000"/"100 000" - ЛІДИРУЮЧЕ число ключа пункту (до "_", якщо є -
    "100_БПШП" -> 100, "30" -> 30), помножене на 1000 (сам номер пункту - це
    сума винагороди В ТИСЯЧАХ гривень: пункт "30" платить 30 000 грн, пункт
    "100" - 100 000 грн тощо) і відформатоване з пробілом-роздільником тисяч -
    шаблони SECTIONS/COMMANDER_SECTIONS (resources/data.json) мають {amount}
    САМЕ на місці цього числа, замість захардкодженого "30 000"/"100 000"
    тощо - підтверджено користувачем: сума в тексті має обчислюватись з
    номера пункту, а не дублюватись окремим рядком у кожному шаблоні (ризик
    розбіжності, якщо колись відредагують один, забувши про інший).

    "" для пунктів без власної суми в тексті (100_СПЕЦКОНТИНГЕНТ/NOT_PAID,
    чий префікс - не число взагалі, або число є, але шаблон просто не містить
    {amount}) - .format() тоді лишає цей kwarg невикористаним, без помилки."""
    prefix = str(template_key).split("_")[0]
    if not prefix.isdigit():
        return ""
    return f"{int(prefix) * 1000:,}".replace(",", " ")


def _add_category_section(
    doc, point_number, template_key, rows, month_int, start_day, end_day, carried_over_cm, section_map_key="SECTIONS",
    headers=TABLE_HEADERS, widths_cm=TABLE_WIDTHS_CM, use_disappearance_date=False, year=None,
):
    """Пункт звичайного рапорту - заголовок будується з шаблону
    STATIK[section_map_key][template_key] (текст із
    {start_date_day}/{end_date_day}/{manth}/{year}/{amount} - для _NOT_PAID_POINT
    у тексті просто немає цих плейсхолдерів, .format() їх і не підставляє), решта -
    див. _add_heading_and_table_section.

    section_map_key - "SECTIONS" (звичайний рапорт, за замовчуванням) чи
    "COMMANDER_SECTIONS" (рапорт на командира/ТВО, generate_report_for_commander_money.py) -
    обидва в data_statik_report_for_get_additional_money, ключ - номер пункту як
    рядок (той самий template_key, що й у категоріях MONEY_REPORT_CATEGORIES/
    COMMANDER_MONEY_REPORT_CATEGORIES).

    headers/widths_cm - заголовки/ширини колонок таблиці (за замовчуванням -
    TABLE_HEADERS/TABLE_WIDTHS_CM); викликач передає NOT_PAID_TABLE_HEADERS для
    template_key == _NOT_PAID_POINT (інша остання колонка - "Підстава для не
    виплати"), чи SPETSKONTYNGENT_TABLE_HEADERS/_WIDTHS_CM (+
    use_disappearance_date=True) для template_key == SPETSKONTYNGENT_VALUE.

    year - рік періоду в тексті (пункт за попередній місяць - його рік: зміни за
    грудень у січневому рапорті); None - обраний рік генерації (YEAR)."""
    if template_key not in STATIK[section_map_key]:
        # Текст пункту - у книзі налаштувань (таблиця "Тексти пунктів"); без нього
        # рапорт раніше падав з голим KeyError посеред генерації.
        column = "Рапорт командира" if section_map_key == "COMMANDER_SECTIONS" else "Рапорт"
        raise SystemExit(
            f'У resources/НАЛАШТУВАННЯ.xlsx (аркуш "Тексти рапорту", таблиця "Тексти пунктів", колонка "{column}") немає тексту для пункту '
            f'"{template_key}" - додайте рядок з цим пунктом (так само, як він записаний на аркуші "Пункти рапорту") і запустіть ще раз.'
        )
    text = STATIK[section_map_key][template_key].format(
        start_date_day=f"{start_day:02d}", end_date_day=f"{end_day:02d}",
        manth=month_genitive_lower(month_int), year=year or YEAR,
        amount=_amount_text_for_point(template_key),
    )
    heading_text = f"{point_number}. {text}"
    return _add_heading_and_table_section(
        doc, heading_text, rows, carried_over_cm, headers=headers, widths_cm=widths_cm, use_disappearance_date=use_disappearance_date,
    )


# Заповнюване вручну "№___ від___" у STATIK["CHANGES_INTRO"], коли для амендованого
# місяця немає відповідного запису в constants.MONEY_REPORT_CHANGES_ORDER_REFERENCES -
# та сама довжина порожнього місця, що й у тексті до появи цього механізму.
_BLANK_ORDER_REFERENCE = "№      від                "


def _add_changes_intro(doc, point_number, order_reference, carried_over_cm):
    """Заголовок пункту "Прошу внести зміни в наказ ... а саме:" - БЕЗ таблиці
    (сама таблиця йде під підпунктами N.1/N.2/... - _add_changes_subsection).
    order_reference - готовий текст (напр. "№1657 від 08.07.2026") з
    content.report_changes.build_changes_entries (перший "lines" запис
    MONEY_REPORT_CHANGES_ORDER_REFERENCES, чий період включає амендований
    місяць) - якщо для амендованого місяця немає відповідного запису (None),
    "№___ від___" лишається порожнім місцем для ручного заповнення, як і раніше."""
    heading_text = f"{point_number}. " + STATIK["CHANGES_INTRO"].format(
        order_reference=order_reference or _BLANK_ORDER_REFERENCE,
    )
    add_paragraph_with_style(doc, heading_text, first_line_indent=34, heading_level=1, font_size=_HEADING_FONT_SIZE_PT)

    usable_width_cm = _usable_text_width_cm(doc)
    heading_height_cm = _estimate_paragraph_height_cm(heading_text, _HEADING_FONT_SIZE_PT, usable_width_cm)
    return carried_over_cm + heading_height_cm


def _add_changes_subsection(doc, point_number, sub_index, label_key, appendix_number, rows, carried_over_cm):
    """Один підпункт "N.M Виключити пункти в Додатку .../Додаток ... доповнити
    наступними пунктами:" + таблиця - той самий заголовок+таблиця+пагінація, що
    й для звичайних пунктів (_add_heading_and_table_section), лише з дворівневим
    номером і appendix_number, підставленим у STATIK[label_key]."""
    heading_text = f"{point_number}.{sub_index} {STATIK[label_key].format(appendix_number=appendix_number)}"
    return _add_heading_and_table_section(doc, heading_text, rows, carried_over_cm)


def _add_changes_sections(doc, point_number, changes_entries, carried_over_cm):
    """Рендерить УСІ записи "Прошу внести зміни..." (build_changes_entries,
    content/report_changes.py) - один пункт (з наступним ЦІЛИМ номером) на КОЖЕН
    попередній місяць, що має файли в resources/changes/, найближчий до обраного
    місяця першим; підпункт N.1/N.2/... - по "Додати" на КОЖЕН пункт (30/100/50)
    цього місяця, що дійсно мав нові/змінені дні.

    "Виключити пункти в Додатку N" тут НЕ рендериться ВЗАГАЛІ, для ЖОДНОГО
    пункту - підтверджено користувачем ("я не маю взагалі бачити виключити"):
    report_changes.build_appendix_pairs_for_month/_delta_rows_for_point завжди
    повертає порожній exclude_rows (перший елемент кожної пари appendix_pairs) -
    ігнорується тут навмисно, а не тому що завжди порожній.

    Рядки "add"-сторони пари ЗАВЖДИ РОЗДІЛЯЮТЬСЯ за "_ВИКЛАСТИ_В_НОВІЙ_РЕДАКЦІЇ"
    (report_changes._delta_rows_for_point - прапорець True для ДВОХ окремих
    причин: point in RESTATE_POINTS, зараз лише 30 - "цей самий пункт тривав",
    АБО upgraded_from_lower_point, БУДЬ-ЯКИЙ пункт із 30/50/100 - "пункт
    ПІДВИЩИВСЯ", напр. 30->100 за ввесь місяць - див. report_changes.py):
    рядки З прапорцем - "CHANGES_RESTATE_LABEL" ("Викласти в новій редакції в
    Додатку N"), рядки БЕЗ прапорця (людина взагалі не фігурувала в prev ні
    цим, ні нижчим пунктом - порожні клітинки, щойно долучилась) - звичайний
    "CHANGES_ADD_LABEL" ("Додаток N доповнити") - підтверджено користувачем:
    "перевидавати" ще неіснуючий запис не має сенсу. ОБИДВА варіанти можуть
    з'явитись для ОДНОГО й того самого пункту/місяця одночасно (для різних
    людей) - тоді рендеряться ДВОМА окремими підпунктами під ТИМ САМИМ номером
    Додатка, "Викласти в новій редакції" ПЕРШИМ, "доповнити" другим -
    підтверджено користувачем (реальний підсумок: пункт 30 - 2 підпункти, 1-й
    "Викласти в новій редакції в Додатку 3" (дні перейшли на 100, решта
    лишилась), 2-й "Додаток 3 доповнити" (людина не фігурувала в prev
    узагалі)). Для БІЛЬШОСТІ пунктів/місяців restate_rows виходить порожнім
    (прапорець ніде не True) - тоді рендериться ЛИШЕ один підпункт,
    "CHANGES_ADD_LABEL", як і раніше, коли ЦЯ розбивка застосовувалась лише
    до пункту 30.

    Запис, чий "appendix_pairs" порожній (лише "extra_points" - 70/170,
    _add_extra_point_sections нижче, рендеряться там, поза цим розділом), тут
    просто пропускається - інакше "N. Прошу внести зміни..." надрукувався б
    без жодного підпункту під собою.

    Повертає (наступний вільний номер пункту, carried_over_cm) - для продовження
    нумерації/заповнення сторінок після цього розділу (у звичайному рапорті після
    нього більше нічого немає, окрім підпису, але сигнатура симетрична решті
    рендер-функцій)."""
    for entry in changes_entries:
        if not entry["appendix_pairs"]:
            continue
        carried_over_cm = _add_changes_intro(doc, point_number, entry.get("order_reference"), carried_over_cm)
        sub_index = 1
        for point, appendix_number, _exclude_rows, add_rows in entry["appendix_pairs"]:
            if not add_rows:  # pragma: no cover - build_appendix_pairs_for_month
                # (report_changes.py) уже кладе в appendix_pairs ЛИШЕ пункти, де є
                # ХОЧ ОДНА зміна (свій докстрінг: "лише для пунктів, де є ХОЧ ОДНА
                # зміна") - add_rows тут порожнім бути не може; лишено як захисна
                # гілка на випадок майбутньої зміни джерела appendix_pairs.
                continue
            new_rows = [row for row in add_rows if not row.get("_ВИКЛАСТИ_В_НОВІЙ_РЕДАКЦІЇ")]
            restate_rows = [row for row in add_rows if row.get("_ВИКЛАСТИ_В_НОВІЙ_РЕДАКЦІЇ")]
            if restate_rows:
                carried_over_cm = _add_changes_subsection(
                    doc, point_number, sub_index, "CHANGES_RESTATE_LABEL", appendix_number, restate_rows, carried_over_cm,
                )
                sub_index += 1
            if new_rows:
                carried_over_cm = _add_changes_subsection(
                    doc, point_number, sub_index, "CHANGES_ADD_LABEL", appendix_number, new_rows, carried_over_cm,
                )
                sub_index += 1
        point_number += 1
    return point_number, carried_over_cm


def _add_extra_point_sections(doc, point_number, changes_entries, carried_over_cm, section_map_key="SECTIONS"):
    """Рендерить "extra_points" (report_changes.build_changes_entries - люди "як
    у звичайному рапорті" в пунктах Додатків 100/50/30 (стиль змін,
    report_changes.STYLE_REGULAR), 70/170 і basis_required_points(),
    "100_СПЕЦКОНТИНГЕНТ"/"100_БПШП"/"100_ВПБП") -
    ВСІ "як у звичайному рапорті" (SECTIONS у resources/data.json, той самий
    _add_category_section, що й для звичайних пунктів - str(section["point"])
    працює однаково і для чисел (70/170), і для готових рядків-ключів
    ("100_СПЕЦКОНТИНГЕНТ" тощо)) - ПОЗА межами "Прошу внести зміни..."
    (_add_changes_sections вище), окремими, звичайними пунктами - підтверджено
    користувачем: "коли є цей статус тоді ми просто відображаємо секції які в
    resources/data.json SECTIONS 100_БПШП 100_ВПБП, 100_СПЕЦКОНТИНГЕНТ" (а не
    "Додаток N доповнити", як раніше). Один пункт (зі своїм цілим номером) на
    КОЖНУ (місяць, точка) пару, де є хоч один рядок - у порядку появи
    changes_entries (найближчий місяць першим), у межах місяця - спершу 70/170
    (report_changes._extra_point_rows_for_month), потім basis_required_points()
    (report_changes._basis_appeared_extra_points_for_month) - порядок їхнього
    об'єднання в "extra_points" (content/report_changes.py).

    Повертає (наступний вільний номер пункту, carried_over_cm), як і решта
    рендер-функцій цього розділу.

    section_map_key="COMMANDER_SECTIONS" - рапорт командира/ТВО: пункт без
    тексту в колонці "Рапорт командира" пропускається з жовтим попередженням
    (раніше ці пункти в рапорті командира не з'являлись узагалі)."""
    for entry in changes_entries:
        for section in entry.get("extra_points", []):
            if section_map_key != "SECTIONS" and str(section["point"]) not in STATIK[section_map_key]:
                print_yellow(
                    f'⚠ Немає тексту пункту "{section["point"]}" для рапорту командира (книга налаштувань, "Тексти '
                    f'пунктів", колонка "Рапорт командира") - пункт за {month_genitive_lower(entry["month"])} пропущено.'
                )
                continue
            carried_over_cm = _add_category_section(
                doc, point_number, str(section["point"]), section["rows"], entry["month"],
                section["period_start_day"], section["period_end_day"], carried_over_cm,
                section_map_key=section_map_key, year=entry.get("year"), **_table_kwargs_for_point(section["point"]),
            )
            point_number += 1
    return point_number, carried_over_cm


def _add_missing_coverage_section(doc, changes_entries):
    """Рендерить "missing_coverage_warnings" (report_changes.build_changes_entries,
    content.document_content_search.collect_missing_document_coverage_warnings) -
    окремим списком у КІНЦІ документа (перед підписом) - підтверджено
    користувачем: "не потрібно щоб в термінал, а у файл word виводились
    відсутні" - раніше ці попередження друкувались у термінал (print_yellow), тепер
    - лише сюди, у сам документ. Збирає попередження з УСІХ записів
    changes_entries (усіх місяців) в ОДИН список - без свого номера пункту (не
    звичайний пункт рапорту, а примітка) - нічого не рендерить, якщо попереджень
    немає взагалі."""
    warnings = [w for entry in changes_entries for w in entry.get("missing_coverage_warnings", [])]
    if not warnings:
        return
    add_paragraph_with_style(doc, STATIK["MISSING_COVERAGE_HEADING"], bold=True)
    for warning in warnings:
        add_paragraph_with_style(doc, warning)
    add_blank_paragraphs(doc, 1)


def _add_footer(doc, narrator_row):
    # REPORT_SHEETS_MARKER - реальна кількість сторінок невідома, поки документ
    # не збережено й не відкрито в самому Word (python-docx не рахує сторінок) -
    # замінюється на справжнє число вже ПІСЛЯ save_docx_safely, викликачем
    # (finalize_report_sheet_count, generators/word_finalize.py).
    add_paragraph_with_style(doc, f"Рапорт подається на {REPORT_SHEETS_MARKER} аркушах.", first_line_indent=34)
    add_blank_paragraphs(doc, 1)

    # narrator_row - той самий, хто підписує рапорт (find_higher_commander на дату
    # підписання - сьогодні, рахує викликач ОДИН раз і використовує і для підпису
    # тут, і для _exclude_commander_and_tvo/build_changes_entries вище).
    role = "Тимчасово виконуючий обов'язки командира" if narrator_row.get("ТВО", False) else "Командир"

    add_signature_block(doc, role, narrator_row)


def finish_report(doc, narrator_row, file_path, progress):
    """Кінець будь-якого рапорту: підпис, сторінка погодження (таблиця
    "Погодження рапорту" книги налаштувань - REPORT_APPROVALS), збереження й
    кількість аркушів через Word (сторінка погодження - зворот останнього
    аркуша, окремо не рахується)."""
    _add_footer(doc, narrator_row)
    has_approvals = add_approvals_page(doc, REPORT_APPROVALS)
    save_docx_safely(doc, file_path)
    progress.advance(_SAVE_WEIGHT)
    finalize_report_sheet_count(file_path, progress=progress, exclude_last_section=has_approvals)


def _flatten_changes_rows_for_logging(changes_entries):
    """Перетворює changes_entries (content.report_changes.build_changes_entries) у
    той самий формат (section_key, rows), що й _build_categories повертає для
    звичайних пунктів - щоб _log_missing_legal_basis попереджала про порожню
    "Підстава для виплати" так само й для рядків "зміни за попередні місяці"
    (підстава минулого місяця могла спиратись на конфігурацію БР/grounds, якої
    вже немає в поточному constants.py - на відміну від звичайних пунктів, це
    цілком реальний сценарій для рядка, що описує МИНУЛИЙ місяць)."""
    flattened = []
    for entry in changes_entries:
        for point, _appendix_number, exclude_rows, add_rows in entry["appendix_pairs"]:
            if exclude_rows:
                flattened.append((f"{point}_CHANGES_EXCLUDE", exclude_rows))
            if add_rows:
                flattened.append((f"{point}_CHANGES_ADD", add_rows))
        for section in entry.get("extra_points", []):
            flattened.append((f"{section['point']}_CHANGES_EXTRA", section["rows"]))
    return flattened


def _log_missing_legal_basis(categories):
    """Попереджає (жовтим у консоль) про кожну людину, чия "Підстава для виплати"
    в рапорті вийшла порожньою (напр. категорія на кшталт "70_РТГр"/"170_РТГр" ще не
    має заповнених "grounds", або весь "general" для неї виключено) - щоб одразу було
    видно, кому саме бракує підстави, не гортаючи весь документ.

    Категорії з "required_basis": False (напр. 10к - "виконання обов'язків військової
    служби", без прив'язки до конкретного БР/наказу) свідомо пропускаються - для них
    порожня підстава ОЧІКУВАНА, а не помилка (див. resolve_category_config).

    Категорії з "use_brs_from_selected_folder": True (напр. МЕДИК пункту 100 - підстава
    береться з щоденних БР, зчитаних з обраної папки з документами) при порожній
    підставі отримують ОКРЕМЕ, зрозуміліше повідомлення - не "кому саме бракує
    підстави", а "папку з документами не було зчитано" (відповідь "Ні" на питання
    "Зчитати обрану папку з документами (для номерів БАТ / БЗ)?" чи в ній просто немає
    потрібних дат) - одне повідомлення на (пункт, категорія), а не по одному на кожну людину.

    "NOT_PAID" (і його секції "Прошу внести зміни..." - NOT_PAID_CHANGES_EXCLUDE/
    NOT_PAID_CHANGES_ADD) - ОКРЕМЕ формулювання ("Немає підстави ДЛЯ НЕ ВИПЛАТИ") -
    підтверджено користувачем: цей пункт описує причину НЕВИПЛАТИ (СЗЧ/задув.), а
    не підставу для виплати, тож типове "Немає підстави для виплати" тут мало б
    протилежний до реального сенс."""
    reported_missing_from_folder = set()
    for section_key, rows in categories:
        point = section_key.split("_", 1)[0]
        is_not_paid = section_key == _NOT_PAID_POINT or section_key.startswith(f"{_NOT_PAID_POINT}_CHANGES")
        for row in rows:
            if row["ПІДСТАВА"] or not row.get("_ПІДСТАВА_ОБОВ'ЯЗКОВА", True):
                continue
            if row.get("_ВИКОРИСТОВУЄ_ОБРАНУ_ПАПКУ"):
                key = (point, row.get("_КАТЕГОРІЯ"))
                if key not in reported_missing_from_folder:
                    reported_missing_from_folder.add(key)
                    print_yellow(f"⚠ Для {point} статус {row.get('_КАТЕГОРІЯ')} завдання не вдалось зчитати.")
                continue
            if is_not_paid:
                print_yellow(f"⚠ Немає підстави для не виплати: {row['ПІБ']} ({section_key}, період {row['ПЕРІОД']})")
            else:
                print_yellow(f"⚠ Немає підстави для виплати: {row['ПІБ']} ({section_key}, період {row['ПЕРІОД']})")


def _log_missing_posada(categories):
    """Попереджає (жовтим у консоль) про кожну людину, чия "Посада" в рапорті
    вийшла порожньою - напр. у ОБЛІК.xlsx для неї не заповнена ця колонка, або
    (для секцій "Прошу внести зміни...", section_key закінчується на
    "_CHANGES_EXCLUDE"/"_CHANGES_ADD") жоден з файлів prev/actual пари цього
    місяця не мав її ПОСАДА, тож content.report_changes._backfill_missing_labels
    просто не мала звідки її взяти - в такому разі повідомлення уточнює, що це
    саме секція змін до наказу."""
    for section_key, rows in categories:
        is_changes_section = section_key.endswith("_CHANGES_EXCLUDE") or section_key.endswith("_CHANGES_ADD")
        for row in rows:
            if row.get("ПОСАДА"):
                continue
            suffix = " в секції зміни до наказу" if is_changes_section else ""
            print_yellow(f"для {row['ПІБ']} немає посади{suffix}")


_EXCLUDED_PEOPLE_LOG_HEADERS = ("ПІДРОЗДІЛ", "ПОСАДА", "ЗВАННЯ", "ПІБ", "ПУНКТ", "ПЕРІОД", "СТАТУС", "ПРИЧИНА")


def _write_excluded_people_log(exclusions, month_int, period_str):
    """ОДИН окремий .xlsx "хто не потрапив у рапорт - причина" (підтверджено
    користувачем: "чому 2 файла це можна в 1") - ОДИН рядок на КОЖНУ подію
    виключення (money_report_helpers.record_exclusion), не на людину: той
    самий в/сл може отримати КІЛЬКА рядків (напр. "Немає підстави для
    100_БПШП" і водночас лишитись у рапорті через ІНШИЙ пункт) - лог фіксує
    КОЖНУ причину окремо, з конкретним ПЕРІОДОМ (де відомий), а не лише
    "людини взагалі немає в рапорті" - підтверджено користувачем. Разом із
    "класичними" виключеннями (ПРВДБ/командир-ТВО/немає підстави/...) сюди ж
    записані й люди, у кого ВЕСЬ місяць - СЗЧ/переведення/загибель
    (money_report_helpers.record_month_long_status_exclusions), і люди з
    днями, чий статус комірки ОБЛІК.xlsx не входить у жодну категорію чи
    взагалі порожній (money_report_helpers.record_uncovered_day_exclusions,
    підтверджено користувачем на реальних прикладах - "Навч"/"ВПСЗ"/порожні
    комірки) - ОБИДВІ викликані ПЕРЕД цією функцією й самі пропускають тих,
    хто вже тут з ІНШОЇ причини, щоб та сама подія не дублювалась.

    Нічого не пише (і не повертає шлях), якщо exclusions порожній - немає
    сенсу створювати порожній файл щомісяця, коли виключень не було."""
    if not exclusions:
        return None
    from openpyxl import Workbook
    from openpyxl.utils import get_column_letter
    from utils.excel_writer import save_workbook_safely

    wb = Workbook()
    ws = wb.active
    ws.title = "Виключення"
    ws.append(list(_EXCLUDED_PEOPLE_LOG_HEADERS))
    for row in exclusions:
        ws.append([row.get(header, "") for header in _EXCLUDED_PEOPLE_LOG_HEADERS])

    for col_idx, header in enumerate(_EXCLUDED_PEOPLE_LOG_HEADERS, start=1):
        widest = max(len(str(row.get(header, ""))) for row in exclusions)
        ws.column_dimensions[get_column_letter(col_idx)].width = min(max(len(header), widest) + 2, 60)

    file_name = f"Рапорт {SHORT_UNIT_BATTALION.upper()} ДВ {month_nominative_upper(month_int).lower()} від {period_str} - не потрапили в рапорт.xlsx"
    file_path = os.path.join(OUTPUT_DIR, file_name)
    save_workbook_safely(wb, file_path)
    print_yellow(f"⚠ {len(exclusions)} виключень з рапорту - деталі в {file_name}")
    return file_path


def process_generate_report_for_get_money(rows_with_data, rows_with_tvo_data, column_names_personel, changes_file_pairs=()):
    date_columns = get_date_columns(column_names_personel)
    if not date_columns:
        print_green("Немає жодної дати за поточний місяць у ОБЛІК.xlsx - рапорт на додаткову винагороду не сформовано.")
        return None

    with report_progress("Рапорт на особовий склад") as progress:
        file_path = _generate_report_for_get_money(
            rows_with_data, rows_with_tvo_data, date_columns, changes_file_pairs, progress,
        )
    print_green(f"- {os.path.basename(file_path)}")
    return file_path


def _generate_report_for_get_money(rows_with_data, rows_with_tvo_data, date_columns, changes_file_pairs, progress):
    month_int = int(MONTH)
    period_str = f"{date_columns[0].strftime('%d.%m.%Y')}-{date_columns[-1].strftime('%d.%m.%Y')}"

    # ОБЛІК.xlsx більше не містить колонки СТАТУС - базового статусу з файлу
    # більше немає (тільки per-day текстове перевизначення категорії), тож сюди
    # завжди передається порожній лookup.
    status_lookup = {}

    # Оригінальний, НЕвідфільтрований список (перш ніж рядок нижче прибере з
    # нього командира/ТВО для тіла рапорту) - потрібен find_higher_commander
    # нижче (як запасний варіант, коли на сьогодні немає активного ТВО) -
    # переданий уже ВІДФІЛЬТРОВАНИЙ rows_with_data ніколи не містив би його, і
    # підпис рапорту завжди лишався б порожнім, навіть коли командир реально є
    # в ОБЛІК.xlsx.
    all_rows_with_data = rows_with_data

    # Той самий, хто підписує ЦЕЙ рапорт (find_higher_commander на дату
    # підписання - сьогодні) - визначає ще й КОГО саме прибрати з тіла рапорту
    # нижче (_exclude_commander_and_tvo) і чиї зміни за попередні місяці
    # лишити в ГОЛОВНОМУ рапорті (build_changes_entries) - підтверджено
    # користувачем: якщо підписує штатний командир (немає активного ТВО на
    # сьогодні) - жоден ТВО не прибирається з ГОЛОВНОГО рапорту (навіть якщо
    # він реально був ТВО частину місяця) - він, як і решта підлеглих, і далі
    # фігурує тут звичайним рядком, а не залишається невидимим у жодному з
    # двох рапортів одразу.
    narrator_row = find_higher_commander(rows_with_tvo_data, all_rows_with_data, HIGHER_COMMANDER_TITLE, datetime.now())

    # Збір усіх виключень (повних і часткових по окремих пунктах) для окремого
    # .xlsx "хто не потрапив у рапорт - причина" (підтверджено користувачем) -
    # _write_excluded_people_log наприкінці цієї функції. record_exclusion
    # (content/money_report_helpers.py) - спільна точка запису.
    exclusions = []

    rows_with_data = _exclude_commander_and_tvo(rows_with_data, rows_with_tvo_data, date_columns, narrator_row, exclusions=exclusions)

    # В/сл, у кого ХОЧ ЗА ОДИН день місяця в комірці ОБЛІК.xlsx стоїть "ПРВДБ"
    # (переведено в підрозділи бригади - виплату здійснює той підрозділ;
    # колишній "ПРВД" - так само) - не потрапляють у рапорт взагалі, незалежно
    # від значень решти їхніх комірок дат. "ПРВДВЧ" (в іншу в/ч - виплату
    # здійснюємо ми) і "СЗЧ" сюди не входять - людина в рапорті, СЗЧ - звичайна
    # категорія пункту "NOT_PAID" (_build_categories нижче).
    rows_with_data = _exclude_by_excluded_day_value(rows_with_data, date_columns, exclusions=exclusions)

    # В/сл, переведений в ІНШУ військову частину ("ПРВДВЧ") - на відміну від
    # "ПРВДБ" вище, з рапорту НЕ прибирається, але рахується лише за дні ДО
    # моменту появи цього статусу - дні ПІСЛЯ порожняться (підтверджено
    # користувачем: див. docstring _blank_days_from_first_prvdvch).
    rows_with_data = _blank_days_from_first_prvdvch(rows_with_data, date_columns)

    # В/сл, у кого СЗЧ триває ВЕСЬ місяць (і був уже в СЗЧ до його початку) - до
    # рапорту не додається взагалі: ні рядком у "NOT_PAID", ні з вимогою підстави
    # для не виплати (підтверджено користувачем - її не виплату вже задокументовано
    # раніше). СЗЧ, що почався ЦЬОГО місяця, сюди не потрапляє (див. нижче).
    rows_with_data = _exclude_szch_whole_month(rows_with_data, date_columns, exclusions=exclusions)

    # В/сл, чий СЗЧ ПОЧАВСЯ цього місяця, хто цього місяця з СЗЧ ПОВЕРНУВСЯ
    # (п.15 розд. XXXIV наказу 260 - "включаючи місяць повернення") чи в кого
    # бодай один день місяця "Задув." (п.15 - "за місяць, у якому здійснено
    # таке порушення", і коли "Задув." тягнеться з минулого місяця) - НЕ
    # отримує оплату за жоден звичайний пункт (30/70/100/170/10), АЛЕ й далі
    # з'являється в "NOT_PAID" за весь місяць (підтверджено користувачем: див. docstring
    # _blank_non_szch_days_for_szch_started_this_month) - ПІСЛЯ ПРВДБ вище, щоб
    # людина з ОБОМА цими статусами лишалась виключеною ПРВДБ цілком (реальний
    # приклад: повернулась з СЗЧ, а тоді була переведена).
    # Разом з останнім днем попереднього місяця: СЗЧ 31-го і 100 з 1-го - теж
    # місяць повернення.
    days_with_reference = with_reference_day(date_columns)
    rows_with_data = _blank_non_szch_days_for_szch_started_this_month(rows_with_data, days_with_reference)
    # "Задув." лише в минулому місяці - цей місяць оплачується, але жовте
    # попередження: виплату знімають за місяць порушення (п.15).
    warn_zaduv_only_in_previous_month(rows_with_data, days_with_reference)

    # Дні-статуси з NOT_PAID_IGNORED_WHEN_CONFIRMED_BY (constants.py - напр.
    # "СЗЧ", підтверджений "РОЗП" чи "Розп" - людину виведено в розпорядження;
    # регістр не важить, рішення користувача 22.12.2026) -
    # ІГНОРУЮТЬСЯ (не потрапляють у "NOT_PAID" узагалі, ні рядком, ні
    # попередженням "Немає підстави для не виплати") - підтверджено
    # користувачем на реальному випадку.
    rows_with_data = _blank_not_paid_days_confirmed_elsewhere(rows_with_data, date_columns)

    categories = _build_categories(rows_with_data, date_columns, status_lookup, exclusions=exclusions)
    changes_entries = build_changes_entries(rows_with_tvo_data, changes_file_pairs=changes_file_pairs, narrator_row=narrator_row)
    changes_rows = _flatten_changes_rows_for_logging(changes_entries)
    combined_for_logging = categories + changes_rows
    _log_missing_legal_basis(combined_for_logging)
    _log_missing_posada(combined_for_logging)
    progress.advance(_PREPARE_WEIGHT)

    # _NOT_PAID_POINT рендериться ОДРАЗУ ПІСЛЯ звичайних пунктів ОБРАНОГО
    # (серпневого) місяця, ПЕРЕД "Прошу внести зміни..." - підтверджено
    # користувачем: обраний місяць - У ПРІОРИТЕТІ (усі його пункти, включно з
    # NOT_PAID, ідуть ПЕРШИМИ), а вже ПОТІМ - зміни за ПОПЕРЕДНІ місяці (за
    # спаданням, найближчий перший) - раніше NOT_PAID рендерився В САМОМУ
    # КІНЦІ документа (після ВСІХ місяців "Прошу внести зміни..."), через що
    # виглядав як частина ЦИХ попередніх місяців, хоча стосується САМЕ
    # обраного (серпневого) місяця. Витягуємо його із загального списку тут
    # (для логування вище він і далі враховувався РАЗОМ з рештою categories).
    not_paid_entry = next((item for item in categories if item[0] == _NOT_PAID_POINT), None)
    categories = [item for item in categories if item[0] != _NOT_PAID_POINT]

    # Частка смуги прогресу на кожен розділ: пункти, NOT_PAID, усі зміни за минулі місяці разом.
    weights = render_weights(
        [len(rows) for _key, rows in categories]
        + [len(not_paid_entry[1]) if not_paid_entry else 0]
        + [sum(len(rows) for _key, rows in changes_rows)]
    )

    doc = Document()
    set_margins(doc, Inches(0.7875), Inches(0.7875), Inches(1.18125), Inches(0.3903))
    add_page_number_header(doc, skip_first_page=True)

    _add_intro(doc, month_int)

    carried_over_cm = 0.0
    point_number = 1
    for (template_key, rows), weight in zip(categories, weights):
        carried_over_cm = _add_category_section(
            doc, point_number, template_key, rows, month_int, date_columns[0].day, date_columns[-1].day, carried_over_cm,
            **_table_kwargs_for_point(template_key),
        )
        point_number += 1
        progress.advance(weight)

    if not_paid_entry:
        _, not_paid_rows = not_paid_entry
        carried_over_cm = _add_category_section(
            doc, point_number, _NOT_PAID_POINT, not_paid_rows, month_int, date_columns[0].day, date_columns[-1].day, carried_over_cm,
            headers=NOT_PAID_TABLE_HEADERS,
        )
        point_number += 1
    progress.advance(weights[len(categories)])

    point_number, carried_over_cm = _add_changes_sections(doc, point_number, changes_entries, carried_over_cm)
    point_number, carried_over_cm = _add_extra_point_sections(doc, point_number, changes_entries, carried_over_cm)
    progress.advance(weights[-1])

    _add_missing_coverage_section(doc, changes_entries)

    file_name = f"Рапорт {SHORT_UNIT_BATTALION.upper()} ДВ {month_nominative_upper(month_int).lower()} від {period_str}.docx"
    file_path = os.path.join(OUTPUT_DIR, file_name)
    finish_report(doc, narrator_row, file_path, progress)
    record_month_long_status_exclusions(all_rows_with_data, date_columns, exclusions)
    record_uncovered_day_exclusions(all_rows_with_data, date_columns, exclusions)
    _write_excluded_people_log(exclusions, month_int, period_str)
    progress.advance(_LOG_WEIGHT)
    return file_path


def process_generate_changes_report(rows_with_data, rows_with_tvo_data, changes_file_pairs):
    """RUN_MODE_CHANGES_ONLY - окремий документ, що містить ЛИШЕ розділи "Прошу
    внести зміни..." за попередні місяці плюс, за наявності, точки 70/170 "як у
    звичайному рапорті" (_add_extra_point_sections - поза межами "Прошу внести
    зміни...") - без решти звичайних пунктів рапорту - для подання самої
    поправки окремо від звичайного щомісячного рапорту. Використовує ту саму
    build_changes_entries/_add_changes_sections(+_add_extra_point_sections), що
    й вбудований розділ у process_generate_report_for_get_money - вміст завжди
    однаковий, лише документ, у який він потрапляє, інший."""
    narrator_row = find_higher_commander(rows_with_tvo_data, rows_with_data, HIGHER_COMMANDER_TITLE, datetime.now())

    changes_entries = build_changes_entries(rows_with_tvo_data, changes_file_pairs=changes_file_pairs, narrator_row=narrator_row)
    if not changes_entries:
        print_green("Немає підтверджених змін за попередні місяці - рапорт на поправки в наказі не сформовано.")
        return None

    with report_progress("Рапорт змін") as progress:
        changes_rows_for_logging = _flatten_changes_rows_for_logging(changes_entries)
        _log_missing_legal_basis(changes_rows_for_logging)
        _log_missing_posada(changes_rows_for_logging)
        progress.advance(_PREPARE_WEIGHT)

        doc = Document()
        set_margins(doc, Inches(0.7875), Inches(0.7875), Inches(1.18125), Inches(0.3903))
        add_page_number_header(doc)

        _add_changes_only_intro(doc)
        point_number, carried_over_cm = _add_changes_sections(doc, 1, changes_entries, 0.0)
        _add_extra_point_sections(doc, point_number, changes_entries, carried_over_cm)
        _add_missing_coverage_section(doc, changes_entries)
        progress.advance(_RENDER_WEIGHT)

        file_name = f"Поправки в наказ {SHORT_UNIT_BATTALION.upper()} за {month_nominative_upper(int(MONTH)).lower()} {YEAR}.docx"
        file_path = os.path.join(OUTPUT_DIR, file_name)
        finish_report(doc, narrator_row, file_path, progress)
    print_green(f"- {file_name}")
    return file_path
