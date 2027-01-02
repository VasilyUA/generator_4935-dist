"""Звірка щойно згенерованого ОБЛІК.xlsx (аркуш "Табель") з книгами
resources/addons: book61 (content/addon_reader.py, інструкція - аркуш "map"
у resources/ОБЛІК.xlsx), ЦВС (content/cvs_reader.py, аркуш "map" самої
книги), журналом обліку БП, журналом лікування й ОБЛІК ППП
(content/ppp_reader.py). Чи відповідає статус у Табелі на кожну дату тому, що
випливає з цих книг: періоди відпусток, відряджень, лікування, адміністративні
накази, втрати, події ППП. Книги будь-якого типу може не бути - звіряються ті,
що є.

Будує mis_match.xlsx у тому самому стилі, що й "Розбіжності БЧС" (mis_match.xlsx)
(write_mismatch_report у content/payment_mismatch_checker.py) - стилі
імпортуються звідти, а не копіюються."""

import difflib
import math
import re
from bisect import bisect_left, bisect_right
from datetime import datetime, timedelta
from typing import NamedTuple

from openpyxl.styles import Alignment
from openpyxl.utils import get_column_letter

from constants import (
    ADDON_ARRIVAL_DAY_SHEETS,
    ADDON_ARRIVAL_DAY_STATUSES,
    ADDON_BOOK_KINDS,
    ADDON_EQUIVALENT_STATUS_GROUPS,
    ADDON_NOT_RETURNED_AFTER_SZCH_STATUSES,
    ADDON_ONE_OF_STATUSES,
    ADDON_PPP_KIND,
    ADDON_PPP_RULES,
    ADDON_REQUIRED_SHEETS,
    ADDON_TABLE_PRIORITY_STATUSES,
    ADDON_TRACKED_STATUSES,
    ADDON_TREATMENT_JOURNAL_KIND,
    ADDON_TREATMENT_JOURNAL_STATUS,
    AFTER_HOURS_ARRIVAL_STATUS,
    DATE_NUMBER_FORMAT,
    DEFAULT_STATUS,
    LEAVE_STATUSES,
    PAYMENT_DUTY_CATEGORIES,
    PAYMENT_NOT_PAID_STATUS,
    PAYMENT_STATUS_CONVERSIONS,
    PAYMENT_STATUS_OVERRIDES,
    PIB_COLUMN_NAME,
    ROZP_STATUS,
    STATUSES_OVER_ROZP,
    TRANSFER_STATUSES,
    VLK_STATUS,
)
from content import ignore_marks
from content.addon_reader import ANY_STATUS, RETURNED_FROM_SZCH_STATUS
from content.commander_message import compose_message, is_empty, people_in
from content.mismatch_workbook import (
    drop_own_sheets,
    open_report_book,
    owns_addon,
    save_report_book,
    used_sheet_titles,
)
from content.ppp_reader import roster_name_in_text
from content.oblik_timesheet import normalize_name, spelled_differently
from content.report_pib_column import PIB_ALIGNMENT, pib_column_width
from content.payment_mismatch_checker import (
    _BORDER,
    _CENTER,
    _display_value,
    _FONT,
    _HEADER_ALIGNMENT,
    _HEADER_FILL,
    _HEADER_FONT,
    _is_number,
    _normalize_for_compare,
    _wrong_pib_issue,
)
from content.unit_check_sheet import (
    HINT_FONT,
    MATCH_FILL,
    MISMATCH_FILL,
    NOT_COMPARED_FILL,
    WARNING_FILL,
    add_filter,
    day_ranges,
    write_message,
)


def _is_payment_category_value(value):
    """Чи value - запис категорії виплати (число чи текст на кшталт
    "100_..."/"10_..." з PAYMENT_STATUS_CONVERSIONS/PAYMENT_STATUS_OVERRIDES),
    а не звичайний текстовий статус. У тих самих словниках є й тотожності
    ("Навч" -> "Навч", "ВПС" -> "ВПС", "Повер" -> "Повер": information_unit
    лише підтверджує точнішу причину, не змінюючи категорії). Їх треба
    розрізняти для _payment_converted_forms: категорія - це та сама ситуація,
    записана інакше, а тотожність - справді інша причина."""
    if _is_number(value):
        return True
    if isinstance(value, str) and "_" in value:
        return value.split("_", 1)[0].isdigit()
    return False


def _payment_converted_forms(status):
    """Усі значення, які apply_payment_values (content/oblik_timesheet.py) міг
    би записати в клітинку Табеля для дня, коли за рапортом статус - status:
    фіксована конвертація (PAYMENT_STATUS_CONVERSIONS[status]) або заміна за
    підтвердженням information_unit (PAYMENT_STATUS_OVERRIDES[status]), - але
    лише значення-категорії (_is_payment_category_value). Книга addons
    визначає факт незалежно, тож "100_БПШП" замість "БПШП" чи 10 замість "ВД" -
    та сама ситуація, записана інакше вже після неї, а не розбіжність.

    Реальні випадки в output/ОБЛІК.xlsx: book61 (аркуш "ШП") очікує "БПШП", а
    в Табелі "100_БПШП"; book61 (аркуш "ВД") очікує "ВД", а в Табелі 10; так
    само "ВПСЗ" (аркуш "ВП") і "100_ВПБП".

    "ВД" і текстове "Навч" навмисно не зводяться
    (PAYMENT_STATUS_OVERRIDES["ВД"]["Навч"] = "Навч" - тотожність, а не
    категорія): ВД і Навч - справжня різниця (_is_training_destination у
    content/daily_report_reader.py). "Навч" ніде не є базовим статусом
    (базові там лише DEFAULT_STATUS і "ВД"), тож для очікуваного "Навч" форм
    немає: число 10 у Табелі проти "Навч" у book61 лишається розбіжністю, а
    не гаситься через "10 ~ ВД"."""
    forms = set()
    converted = PAYMENT_STATUS_CONVERSIONS.get(status)
    if converted is not None and _is_payment_category_value(converted):
        forms.add(converted)
    # Категорія підрозділу, записана як є (рядок "Заміни для виплат" на
    # кшталт "X | 100 | 100"), - це кінець статусу, а не інший запис того
    # самого статусу, тож не форма.
    for info_unit_value, replacement in PAYMENT_STATUS_OVERRIDES.get(status, {}).items():
        if _is_payment_category_value(replacement) and info_unit_value != replacement:
            forms.add(replacement)
    # Статус, яким information_unit уточнює інший базовий статус, - теж форма:
    # "БЗВП"/"Адап"/"НОВ" у клітинці "РВЗ" записуються числом 10
    # (PAYMENT_STATUS_OVERRIDES[DEFAULT_STATUS]). Реальний випадок: журнал
    # обліку БП очікує "БЗВП", а Табель для виплат каже 10.
    for override_map in PAYMENT_STATUS_OVERRIDES.values():
        replacement = override_map.get(status)
        if replacement is not None and _is_payment_category_value(replacement):
            forms.add(replacement)
    return forms


def _paid_as(status):
    """Категорії виплати, якими статус оплачується за будь-яких обставин:
    фіксована конвертація (ППД -> 10) чи заміна, коли саме цей статус подає
    information_unit (БЗВП/Адап/НОВ/ВД -> 10). Без можливих уточнень базового
    статусу: РВЗ лише може стати 10."""
    forms = {PAYMENT_STATUS_CONVERSIONS.get(status)}
    forms.update(override_map.get(status) for override_map in PAYMENT_STATUS_OVERRIDES.values())
    return {_normalize_for_compare(form) for form in forms if form is not None and _is_payment_category_value(form)}


def status_options(status):
    """Статуси, будь-який з яких підходить (ADDON_ONE_OF_STATUSES), або сам status."""
    return ADDON_ONE_OF_STATUSES.get(status, (status,)) if isinstance(status, str) else (status,)


def _is_status_or_its_form(value, statuses):
    """Чи значення Табеля - один зі statuses або його форма для виплат."""
    normalized = _normalize_for_compare(value)
    return any(
        normalized in {_normalize_for_compare(form) for form in (status, *_payment_converted_forms(status))}
        for status in statuses
    )


def _not_returned_after_szch(actual):
    """Чи статус Табеля каже, що людина після СЗЧ так і не повернулась на
    службу: ADDON_NOT_RETURNED_AFTER_SZCH_STATUSES чи їхня форма для виплат."""
    return _is_status_or_its_form(actual, ADDON_NOT_RETURNED_AFTER_SZCH_STATUSES)


def _is_leave(status):
    """LEAVE_STATUSES: у файлі для виплат ВПБП записаний як 100_ВПБП."""
    return _is_status_or_its_form(status, LEAVE_STATUSES)


def _statuses_match(expected, actual):
    if expected == ANY_STATUS:
        return True
    if _normalize_for_compare(expected) == _normalize_for_compare(RETURNED_FROM_SZCH_STATUS):
        return not _not_returned_after_szch(actual)
    if len(status_options(expected)) > 1 or len(status_options(actual)) > 1:
        return any(_statuses_match(option_expected, option_actual)
                   for option_expected in status_options(expected) for option_actual in status_options(actual))
    expected_normalized = _normalize_for_compare(expected)
    actual_normalized = _normalize_for_compare(actual)
    if expected_normalized == actual_normalized:
        return True
    # Очікується сама категорія виплати (журнал обліку БП: "закордон" - 10):
    # збіг і для статусу в Табелі, що нею оплачується завжди (ППД/БЗВП/НОВ/
    # Адап/ВД -> 10), але не для "РВЗ", який лише може стати 10.
    if _is_number(expected) and expected_normalized in _paid_as(actual):
        return True
    for group in ADDON_EQUIVALENT_STATUS_GROUPS:
        normalized_group = {_normalize_for_compare(status) for status in group}
        if expected_normalized in normalized_group and actual_normalized in normalized_group:
            return True
    for expected_status, tabel_statuses in ADDON_TABLE_PRIORITY_STATUSES.items():
        if expected_normalized == _normalize_for_compare(expected_status) and any(
            actual_normalized == _normalize_for_compare(status) for status in tabel_statuses
        ):
            return True
    return any(actual_normalized == _normalize_for_compare(form) for form in _payment_converted_forms(expected))


# Прибуття з аркуша "Прибулі у ВД" (РРез -> ППД -> будь-який статус у день
# прийому посади, read_rrez_tvo_periods) на весь свій проміжок переважає
# будь-який паралельний період book61 (реальний випадок: ТВО і "ППД" з тієї
# самої дати, а "ППД" з аркуша ППД має тривати лише після прийому посади).
# Тому такі записи накладаються останніми, поверх решти, хоч би коли
# починались.
_PRIORITY_SOURCE_SHEETS = ("Прибулі у ВД",)


def _accepted_on_arrival_day(record, date_value, actual, status=None):
    """День прибуття з ADDON_ARRIVAL_DAY_SHEETS: людина вже прибула, тож
    значення з ADDON_ARRIVAL_DAY_STATUSES у Табелі цього дня ("РВЗ" - рішення
    користувача, "НОВ"/"Адап" після навчання) - не розбіжність. status -
    статус за значенням клітинки (_status_behind): у Табелі для виплат "НОВ"
    записаний як 10. Статус самого аркуша теж лишається правильним
    (_statuses_match)."""
    if record["source_sheet"] not in ADDON_ARRIVAL_DAY_SHEETS or record.get("arrival_date") != date_value:
        return False
    accepted = {str(_normalize_for_compare(arrived)) for arrived in ADDON_ARRIVAL_DAY_STATUSES}
    return any(str(_normalize_for_compare(value)) in accepted for value in (actual, status) if value is not None)


def _next_status_on_arrival_day(records, record, date_value, actual, status):
    """День прибуття запису record (arrival_date - ВЛК з документом, виписка
    зі шпиталю, повернення з відпустки) - уже й перший день наступного
    статусу: якщо інший запис людини починається того самого дня зі статусом
    Табеля, це не розбіжність. Реальний випадок: ЦВС - документ ВЛК від 18.12,
    book61 - ВЛК по 18.12 і ППД з 18.12, у Табелі 18.12 - 10 (ППД), а звірка
    чекала ВЛК."""
    if record.get("arrival_date") != date_value:
        return False
    return any(
        other is not record and other["start_date"] == date_value
        and any(_statuses_match(other["status"], value) for value in (actual, status) if value is not None)
        for other in records
    )


def _still_away_on_planned_return(records, date_value, actual, status):
    """Плановий день повернення (planned_return - лише "Дата 08 ранку", без
    "Дата прибуття", content/addon_reader.py): чи людина ще могла не прибути,
    тобто в Табелі цього дня статус того самого запису. Реальний випадок: ВП
    10.11, "Дата 08 ранку" 27.11, прибуття не записано, а файл БЧС підрозділу
    вже має на 27.11 "ВП" - розбіжністю це не було б, лише якщо "ВП" і далі."""
    return any(
        record.get("planned_return") == date_value
        and any(_statuses_match(record["status"], value) for value in (actual, status) if value is not None)
        for record in records
    )


def _paint(timeline, record, start, end, dates):
    """dates - відсортовані дати шкали. Перебираються лише дні самого запису:
    у звірці книг між собою шкала охоплює роки, а не місяць."""
    for date_value in dates[bisect_left(dates, start):bisect_right(dates, end)]:
        timeline[date_value] = record


# Остаточні й адміністративні статуси не "повертаються" після пізніших подій:
# будь-який новіший період означає, що вони вже не діють (людина знову на
# службі чи запис book61 застарів). Реальний випадок: "Звіль" з Алф2 за 2025
# рік (відкритий період) "повертався" після ВЛК у 2026, хоча пізніші
# ШП/ВП/ВЛК прямо свідчать, що людина на службі. З "СЗЧ" так само: пізніша
# відпустка чи відрядження означає, що людина вже повернулась (СЗЧ з лютого
# 2026 "повертався" після ВП у жовтні).
_SUPERSEDED_BY_LATER_STATUSES = ("Звіль", *TRANSFER_STATUSES, "полон", "Загиб", "Смерть", "БЗ", "Розп", "СЗЧ")

# Відкритий період (кінця в книзі немає) решти статусів так само закінчується
# перед пізнішою подією. Реальний випадок (книга ЦВС): лікування без "Дата
# виписки" поверталось після пізніших ВЛК/ВП і тягнулось до кінця місяця.
# Виняток - ППД: туди людина повертається після лікування чи ТВО.
_RESUMING_OPEN_STATUSES = ("ППД",)


def _ends_at_next_event(record):
    if record["status"] in _SUPERSEDED_BY_LATER_STATUSES:
        return True
    if record["end_date"] is not None:
        return False
    # Відкритий запис "Прибулі у ВД" (посаду ще не прийнято) накладається
    # поверх решти, тож навіть "ППД" з нього закінчується перед пізнішою
    # подією. Реальний випадок: зарахування 08.10 без прийому посади, далі
    # відпустка 21.10 - інакше "ППД" перекрив би відпустку.
    return record["status"] not in _RESUMING_OPEN_STATUSES or record["source_sheet"] in _PRIORITY_SOURCE_SHEETS


def _known_end_of_open_period(record, records):
    """Кінець відкритого періоду, відомий з іншого запису того самого статусу
    (інша книга знає, коли цей епізод закінчився): найраніший кінець такого
    запису, що не закінчився до початку цього, або None. Реальний випадок:
    book61 "ВЛК" з 14.10 без "Кінець (ВЛК)", ЦВС - ВЛК 14.10-20.10 (документ
    "від 20.10.2026"). ВЛК тягнулась до кінця місяця, бо запис ЦВС починався
    того самого дня, а не пізніше, і _ends_at_next_event його не враховує."""
    if record["end_date"] is not None or record["status"] in _RESUMING_OPEN_STATUSES:
        return None
    known_ends = [
        other["end_date"] for other in records
        if other is not record and set(status_options(other["status"])) & set(status_options(record["status"]))
        and _ends_the_same_episode(record, other)
    ]
    return min(known_ends) if known_ends else None


def _ends_the_same_episode(record, other):
    """Чи кінець other - кінець того самого епізоду, що й відкритий record:
    other закінчився після початку record або того самого дня, але й
    почався того самого дня (ВЛК з документом того ж дня). Не підходять
    попередній епізод, що закінчився в день початку record (реальний випадок:
    виписка з однієї лікарні й госпіталізація до іншої 16.10 обривали нове
    лікування 16.10), і одноденний запис без документа (end_assumed: ЦВС ВЛК
    лише з датою проходження обривав ВЛК book61)."""
    end = other["end_date"]
    if end is None or other.get("end_assumed"):
        return False
    start = record["start_date"]
    return end > start or (end == start and other["start_date"] == start)


def _period_end(record, records, last_date):
    """Останній день запису на шкалі людини (records - її записи, правила - у
    _paint_timeline)."""
    end = record["end_date"] or _known_end_of_open_period(record, records) or record.get("planned_end") or last_date
    if _ends_at_next_event(record):
        # Запис без документа (end_assumed: ЦВС ВЛК лише з датою
        # проходження) - не подія, після якої період закінчився: сам день
        # ВЛК однаково накладається поверх. Реальний випадок: БПШП з 15.10
        # без виписки, ЦВС ВЛК 28.10 без документа - 29.10 лишався без
        # жодного запису, хоча людина й далі на лікуванні.
        later_starts = [other["start_date"] for other in records
                        if other["start_date"] > record["start_date"] and not other.get("end_assumed")]
        if later_starts:
            end = min(end, min(later_starts) - timedelta(days=1))
    return end


# book61 "ШП", рядок "після полону" (addon_reader: "after_captivity"): до "Дата
# вибуття" людина була в полоні (рішення користувача 23.12.2026). Коли полон
# почався, рядок не каже, тож запис полону - з першого звіреного дня Табеля.
_CAPTIVITY_STATUS = "полон"
_BEFORE_RETURN_FROM_CAPTIVITY = "{sheet} (до прибуття з полону)"


def _with_captivity_before_return(records, first_date):
    """records людини і, якщо серед них є лікування після полону, запис
    "полон" від first_date (перший звірений день) до дня перед найранішим
    таким лікуванням - у тій самій книзі, аркуш "ШП (до прибуття з полону)".
    Найраніший - бо "після полону" буває й переписане в рядки переведення до
    іншого шпиталю. Повернення з полону не пізніше first_date - нічого не
    додається. На шкалі (_paint_timeline) цей запис перекриває давніші записи
    будь-якої книги, а пізніші, що почались до повернення, - його."""
    returns = [record for record in records if record.get("after_captivity")]
    if not returns or first_date is None:
        return records
    first_return = min(returns, key=lambda record: record["start_date"])
    if first_return["start_date"] <= first_date:
        return records
    return [*records, {
        "pib_raw": first_return["pib_raw"], "status": _CAPTIVITY_STATUS, "start_date": first_date,
        "end_date": first_return["start_date"] - timedelta(days=1), "arrival_date": None,
        "source_sheet": _BEFORE_RETURN_FROM_CAPTIVITY.format(sheet=first_return["source_sheet"]),
        "source_file": first_return["source_file"],
    }]


def _paint_timeline(records, date_columns, last_date):
    """{дата Табеля: запис, що її покриває} - одна послідовна шкала з усіх
    періодів людини в усіх книгах resources/addons. Записи накладаються за
    датою початку, пізніший поверх попереднього, тож кожен період фактично
    триває до дня перед початком наступного ("ППД -> ШП -> СЗЧ"). Якщо
    пізніший закінчився раніше, ніж за книгою мав закінчитись попередній,
    попередній після нього продовжується (напр. ППД після ТВО).

    Винятки (_ends_at_next_event): _SUPERSEDED_BY_LATER_STATUSES і відкриті
    періоди (end_date None, крім _RESUMING_OPEN_STATUSES) закінчуються за день
    до будь-якої пізнішої події й після неї не продовжуються. Відкритий
    період, чий кінець знає інша книга (_known_end_of_open_period),
    закінчується там само, а з кінцем за планом (planned_end) - не пізніше
    нього. Записи з _PRIORITY_SOURCE_SHEETS ("Прибулі у ВД") накладаються
    останніми; відкритий такий запис (навіть "ППД") теж закінчується перед
    пізнішою подією. Відкритий період без пізніших подій триває до останньої
    колонки-дати."""
    ordered = sorted(records, key=lambda r: (r["source_sheet"] in _PRIORITY_SOURCE_SHEETS, r["start_date"]))
    dates = sorted(date_value for _col_idx, date_value in date_columns)
    timeline = {}
    for record in ordered:
        _paint(timeline, record, record["start_date"], _period_end(record, records, last_date), dates)
    return timeline


# Поріг схожості слова ПІБ з опискою - той самий, що й для описок у рапортах
# (content/oblik_timesheet.py, _TYPO_HINT_SIMILARITY_CUTOFF).
_NAME_TYPO_SIMILARITY = 0.8
# Слово, довше за інше на стільки літер чи більше, а в решті - те саме, - вже
# інше слово, а не описка: "ПЕРШИЙ" і "ПЕРШИЙЧУК" - різні прізвища (реальний
# випадок: давній запис ОБЛІК ППП, схожість якраз 0.8).
_DIFFERENT_ENDING_LENGTH = 3


def _is_typo_of(word, roster_word):
    """Чи word - те саме слово ПІБ з опискою (_NAME_TYPO_SIMILARITY), а не інше
    слово з довшим закінченням (_DIFFERENT_ENDING_LENGTH)."""
    shorter, longer = sorted((word, roster_word), key=len)
    if longer.startswith(shorter) and len(longer) - len(shorter) >= _DIFFERENT_ENDING_LENGTH:
        return False
    return difflib.SequenceMatcher(None, word, roster_word).ratio() >= _NAME_TYPO_SIMILARITY


def _misspelled_roster_name(addon_normalized, roster_words):
    """Табельне ПІБ тієї самої людини, записане в книзі з описками: хоч одне
    слово з трьох однакове, а решта схожі (_is_typo_of), і такий
    кандидат рівно один. Реальні випадки: Табель - "Констянтин", book61 -
    "Костянтин", ЦВС - "Константин", прізвище й по батькові однакові; у журналі
    лікування описки і в прізвищі, і в імені, однакове лише по батькові. Інакше
    None. "Петро"/"Павло" чи "Олександр"/"Олексій" (різні люди з однаковим
    прізвищем і по батькові) поріг не проходять. roster_words - [(ПІБ Табеля,
    його слова)] лише з трьох слів."""
    words = addon_normalized.split()
    if len(words) != 3:
        return None
    candidates = []
    for roster_name, roster_name_words in roster_words:
        different = [i for i in range(3) if words[i] != roster_name_words[i]]
        if len(different) < 3 and all(_is_typo_of(words[i], roster_name_words[i]) for i in different):
            candidates.append(roster_name)
    return candidates[0] if len(candidates) == 1 else None


def roster_name_finder(person_rows):
    """find(нормалізоване ПІБ книги) -> ПІБ Табеля тієї самої людини: точне,
    злите без пробілу ("Перший ПершийПерший") чи з описками
    (_misspelled_roster_name). Нікого не знайдено - ПІБ як є."""
    roster_words = [(name, name.split()) for name in person_rows if len(name.split()) == 3]
    glued = {}
    for name in person_rows:
        glued.setdefault(name.replace(" ", ""), []).append(name)

    def find(name):
        if name in person_rows:
            return name
        same = glued.get(name.replace(" ", ""), ())
        return same[0] if len(same) == 1 else _misspelled_roster_name(name, roster_words) or name

    return find


def _attach_misspelled_records(grouped, person_rows):
    """Записи книги з ПІБ, якого немає в Табелі, - людині Табеля, якщо це та
    сама людина з опискою в ПІБ (_misspelled_roster_name), а не просто хтось,
    кого в Табелі немає. Звіт тоді показує обидва написання ПІБ (як і для
    апострофа), бо record["pib_raw"] лишається написанням книги. Не
    приєднується, якщо в цій самій книзі вже є записи з точним табельним ПІБ:
    тоді книга знає людину Табеля, а схоже ПІБ - інша людина. Журналу лікування
    й ОБЛІК ППП це не стосується: там людина буває кілька разів, і один рядок
    може бути правильним, а інший - з опискою."""
    exact = {(name, record["source_file"]) for name, records in grouped.items() if name in person_rows
             for record in records if not _is_treatment_record(record) and not _is_ppp_record(record)}
    roster_words = [(name, name.split()) for name in person_rows if len(name.split()) == 3]
    attached = {name: list(records) for name, records in grouped.items()}
    for name, records in grouped.items():
        if name in person_rows:
            continue
        roster_name = _misspelled_roster_name(name, roster_words)
        if roster_name is None:
            continue
        moved = [record for record in records if (roster_name, record["source_file"]) not in exact]
        attached.setdefault(roster_name, []).extend(moved)
        attached[name] = [record for record in records if record not in moved]
    return attached


_NO_RECORD_LABEL = "немає запису на аркуші {sheet}"


def _status_targets(mapping, files_by_kind):
    """[(нормалізовані форми статусу - сам статус і його форми в ОБЛІК для
    виплат, назва книги, аркуш)] з mapping {статус: (тип книги, аркуш)} - лише
    для книг, які звірялись (files_by_kind {тип: назва})."""
    return [
        ({_normalize_for_compare(form) for form in (status, *_payment_converted_forms(status))},
         files_by_kind[kind], sheet)
        for status, (kind, sheet) in mapping.items() if kind in files_by_kind
    ]


def _target_for(actual, targets):
    """(назва книги, аркуш) першого з targets, до якого належить статус
    Табеля actual, або None."""
    normalized = _normalize_for_compare(actual)
    return next(((source_file, sheet) for forms, source_file, sheet in targets if normalized in forms), None)


def _covered_by_sheet(records, source_file, sheet, date_value):
    """Чи є на аркуші sheet книги source_file запис на date_value - з
    плановим днем повернення (_still_away_on_planned_return) включно."""
    return any(
        record["source_file"] == source_file and record["source_sheet"] == sheet
        and record["start_date"] <= date_value
        and (record["end_date"] is None or date_value <= record["end_date"]
             or date_value == record.get("planned_return"))
        for record in records
    )


def _status_behind(timesheet, row_idx, date_value, actual):
    """Статус за значенням клітинки: число (10 - це і ВД, і ППД, і БЗВП...) чи
    текст-категорія (10_МЕД - це і ШП, і ЛМР, і ВЛК) не кажуть, запис якої
    книги мав би бути. Вид оплати людини на службі (100/30/70/170) статусу не
    замінює: None, запису в книгах не потребує."""
    key = (row_idx, date_value)
    if _is_number(actual):
        return timesheet.statuses_behind_numbers.get(key)
    if _is_payment_category_value(actual):
        return timesheet.statuses_behind_categories.get(key, actual)
    if actual == PAYMENT_NOT_PAID_STATUS:
        # Не виплачувати (content/payment_eligibility.py::correct_payments) - теж
        # лише вид оплати: статус - за колишньою виплатою (у готовому файлі
        # його відтворює check_addon_mismatches._restore_facts_from_reports).
        return timesheet.statuses_behind_categories.get(key) or timesheet.statuses_behind_numbers.get(key)
    return actual


def _shown_status(timesheet, row_idx, date_value, actual):
    """Що показує звіт замість значення клітинки: звіт читають за статусами, а
    числа й коди - лише вид оплати (рішення користувача). 30/70/100/170 - це
    РВЗ, а 10, 10_МЕД чи 100_БПШП - статус за ними (_status_behind). Значення
    лишається, лише якщо статус за ним невідомий (немає рапортів)."""
    if actual in PAYMENT_DUTY_CATEGORIES:
        return DEFAULT_STATUS
    return _status_behind(timesheet, row_idx, date_value, actual) or actual


def _shown_expected(expected):
    """Що показує звіт замість очікуваного числа: книга може очікувати саму
    категорію виплати (журнал обліку БП: "закордон" - 10), і тоді це статуси,
    які нею оплачуються."""
    if not _is_number(expected):
        return expected
    statuses = {*PAYMENT_STATUS_CONVERSIONS, *(status for override_map in PAYMENT_STATUS_OVERRIDES.values()
                                               for status in override_map)}
    paid = [status for status in statuses if isinstance(status, str) and _normalize_for_compare(expected) in _paid_as(status)]
    return "/".join(sorted(paid)) or expected


_NO_TREATMENT_RECORD_LABEL = "немає запису в журналі лікування"


def _is_ppp_record(record):
    """Запис книги ОБЛІК ППП (content/ppp_reader.py)."""
    return record.get("kind") == ADDON_PPP_KIND


def _is_treatment_record(record):
    return not _is_ppp_record(record) and record["status"] == ADDON_TREATMENT_JOURNAL_STATUS


def _book_label(record):
    """Назва книги у звіті. Назва файлу журналу лікування - ціле речення."""
    return ADDON_BOOK_KINDS[ADDON_TREATMENT_JOURNAL_KIND] if _is_treatment_record(record) else record["source_file"]


def _record_source(record):
    """Запис для колонки "Джерело": "файл: аркуш". Аркуші журналу лікування -
    лише за роками, а дати й так видно."""
    if _is_treatment_record(record):
        return _book_label(record)
    return f"{_book_label(record)}: {record['source_sheet']}"


def _treatment_timelines(records, date_columns, last_date):
    """Дві шкали {дата Табеля: запис журналу лікування} людини. Журнал
    звіряється окремо: у спільній шкалі його "будь-який із цих статусів"
    перекрив би точніші записи book61 і ЦВС і сховав би їхні розбіжності.

    Виписку в журналі часто не заповнюють, тож перша шкала вимагає лікування в
    Табелі лише до пізнішої події будь-якої книги (records - усі записи
    людини), а друга лише підтверджує статус лікування: запис без виписки
    покриває всі дні далі. Реальний випадок: людину перевели до іншої лікарні,
    у book61 і ЦВС новий рядок, а в журналі той самий, без виписки."""
    dates = sorted(date_value for _col_idx, date_value in date_columns)
    required, confirming = {}, {}
    for record in sorted(filter(_is_treatment_record, records), key=lambda r: r["start_date"]):
        _paint(required, record, record["start_date"], _period_end(record, records, last_date), dates)
        _paint(confirming, record, record["start_date"], record["end_date"] or last_date, dates)
    return required, confirming


def _compare_with_treatment_journal(by_file, timelines, targets, date_value, actual, status, roster_pib_raw):
    """День Табеля проти журналу лікування (_treatment_timelines). Є запис - у
    Табелі має бути один зі статусів журналу, крім дня виписки: тоді вже може
    бути наступний статус (РВЗ, ППД, СЗЧ...), і крім відпустки (LEAVE_STATUSES):
    вона має пріоритет. Немає запису, а статус з targets (_status_targets) -
    розбіжність, і в ній, як і в зворотній перевірці, показується статус
    (status)."""
    required, confirming = timelines
    target = _target_for(status, targets)
    record = required.get(date_value) or (confirming.get(date_value) if target else None)
    if record is not None:
        source_file, pib_raw, source = record["source_file"], record["pib_raw"], _record_source(record)
        accepted = date_value == record["arrival_date"] or _is_leave(status)
        day = (actual, actual if accepted else record["status"])
    elif target is not None:
        source_file, pib_raw, source = target[0], roster_pib_raw, ADDON_BOOK_KINDS[ADDON_TREATMENT_JOURNAL_KIND]
        day = (status, _NO_TREATMENT_RECORD_LABEL)
    else:
        return
    entry = by_file.setdefault(source_file, {"dates": {}, "sources": [], "pib_raw": pib_raw})
    entry["dates"][date_value] = day
    if source not in entry["sources"]:
        entry["sources"].append(source)


# ---------------------------------------------------------------- ОБЛІК ППП
# Книга подій (content/ppp_reader.py), а не облік днів: з нею звіряються лише
# статуси групи "ОБЛІК ППП: має бути запис" (ADDON_PPP_RULES) - окремо від
# спільної шкали (як журнал лікування) і на власному аркуші звіту. Рапорт у
# ППП пишуть у день події чи на кілька днів пізніше (реальні дані: СЗЧ - на
# 0-5 днів після початку за book61, зниклі безвісти - на 1-11), тож запис
# підтверджує статус і за _PPP_REPORT_DELAY до дати події.
_PPP_REPORT_DELAY = timedelta(days=14)
_PPP_DEFAULT_SHEETS = {"szch": "СЗЧ", "missing": "ЗНИКЛІ БЕЗВІСТІ", "combat": "ТРАМИ-ПОРАНЕННЯ"}
_PPP_NO_RECORD_LABELS = {
    "szch": _NO_RECORD_LABEL,
    "missing": _NO_RECORD_LABEL,
    "combat": "немає запису про поранення чи бойове травмування на аркуші {sheet}",
    "alcohol": "немає запису про алкоголь чи наркотики за цей місяць",
    "arrest": "немає запису про арешт",
}
_PPP_LAST_RECORD_NOTE = " (останній запис аркуша - {last:%d.%m.%Y})"


class _PppCheck(NamedTuple):
    source_file: str  # назва книги ОБЛІК ППП серед звірених
    targets: list  # [(форми статусу - _ppp_form, правило)] статусів ADDON_PPP_RULES
    sheets: dict  # {правило: аркуш книги} - для мітки й колонки "Джерело"
    last_dates: dict  # {правило: найпізніша дата події в книзі}
    alcohol_status: object  # код групи для правила alcohol ("Задув.") чи None - прямої перевірки немає
    last_date: object  # останній звірений день Табеля


def _ppp_form(value):
    """Значення для зіставлення з ППП: як _normalize_for_compare, але без
    крапки в кінці - у Табелі буває "Задув" замість коду "Задув."."""
    normalized = _normalize_for_compare(value)
    return normalized.rstrip(".") if isinstance(normalized, str) else normalized


def _ppp_check(period_records, files_by_kind, last_date):
    """_PppCheck для find_period_mismatches або None - книги ОБЛІК ППП серед
    звірених немає чи група "ОБЛІК ППП: має бути запис" порожня."""
    source_file = files_by_kind.get(ADDON_PPP_KIND)
    if source_file is None or not ADDON_PPP_RULES:
        return None
    targets = [({_ppp_form(form) for form in (status, *_payment_converted_forms(status))}, rule)
               for status, rule in ADDON_PPP_RULES.items()]
    found_sheets, last_dates = {}, {}
    for record in filter(_is_ppp_record, period_records):
        rule, start = record["ppp_rule"], record["start_date"]
        found_sheets.setdefault(rule, record["source_sheet"])
        last_dates[rule] = max(last_dates.get(rule, start), start)
    sheets = {rule: found_sheets.get(rule, sheet) for rule, sheet in _PPP_DEFAULT_SHEETS.items()}
    alcohol_status = next((status for status, rule in ADDON_PPP_RULES.items() if rule == "alcohol"), None)
    return _PppCheck(source_file, targets, sheets, last_dates, alcohol_status, last_date)


def _ppp_rule_for(value, targets):
    """Правило ППП статусу Табеля value (сам статус чи його форма для виплат)
    або None - статус з ППП не звіряється."""
    if value is None:
        return None
    form = _ppp_form(value)
    return next((rule for forms, rule in targets if form in forms), None)


def _month_end(day):
    return (day.replace(day=28) + timedelta(days=4)).replace(day=1) - timedelta(days=1)


def _ppp_covers(record, date_value):
    """Чи запис ППП підтверджує свій статус у день date_value: алкоголь - увесь
    місяць події (і _PPP_REPORT_DELAY до неї, якщо це ще попередній місяць),
    решта - з _PPP_REPORT_DELAY до події по повернення включно (немає - без
    кінця)."""
    start = record["start_date"]
    if record["ppp_rule"] == "alcohol":
        return min(start.replace(day=1), start - _PPP_REPORT_DELAY) <= date_value <= _month_end(start)
    return start - _PPP_REPORT_DELAY <= date_value and (record["end_date"] is None or date_value <= record["end_date"])


def _add_ppp_day(by_file, source_file, pib_raw, source, date_value, day):
    entry = by_file.setdefault(source_file, {"dates": {}, "sources": [], "pib_raw": pib_raw})
    entry["dates"][date_value] = day
    if source not in entry["sources"]:
        entry["sources"].append(source)


def _compare_with_ppp(by_file, ppp, records, date_value, actual, status, roster_pib_raw):
    """День Табеля проти ОБЛІК ППП (ppp - _ppp_check; records - записи ППП
    людини). Статус з ADDON_PPP_RULES (сире значення клітинки чи статус за
    ним, _status_behind), якого не підтверджує жоден запис його правила
    (_ppp_covers), - розбіжність з міткою, що саме шукалось; на аркушах СЗЧ,
    зниклих і поранень - з датою останнього запису аркуша (книгу могли ще не
    дописати). Пряма перевірка (рішення користувача): запис про алкоголь чи
    наркотики - "Задув." увесь місяць події, тож інше значення в звірені дні
    цього місяця - теж розбіжність."""
    if ppp is None:
        return
    rule = _ppp_rule_for(actual, ppp.targets) or _ppp_rule_for(status, ppp.targets)
    if rule is not None and not any(record["ppp_rule"] == rule and _ppp_covers(record, date_value) for record in records):
        sheet = ppp.sheets.get(rule)
        label = _PPP_NO_RECORD_LABELS[rule].format(sheet=sheet)
        if sheet is not None and rule in ppp.last_dates:
            label += _PPP_LAST_RECORD_NOTE.format(last=ppp.last_dates[rule])
        source = f"{ppp.source_file}: {sheet}" if sheet is not None else ppp.source_file
        _add_ppp_day(by_file, ppp.source_file, roster_pib_raw, source, date_value,
                     (status if status is not None else actual, label))
        return
    if rule == "alcohol" or ppp.alcohol_status is None:
        return
    record = next((record for record in records if record["ppp_rule"] == "alcohol"
                   and record["start_date"] <= ppp.last_date
                   and (record["start_date"].year, record["start_date"].month) == (date_value.year, date_value.month)),
                  None)
    if record is not None:
        _add_ppp_day(by_file, record["source_file"], record["pib_raw"], _record_source(record), date_value,
                     (actual, ppp.alcohol_status))


def _with_ppp_names(period_records, timesheet):
    """Записи ОБЛІК ППП, де ПІБ - у реченні (ppp_reader: "free_text", аркуш
    "РІЗНЕ"), - з табельним ПІБ людини, яку речення називає
    (roster_name_in_text); не названо нікого з Табеля - запис відкидається:
    звіряти його нема з ким. Решта записів - як є."""
    if not any(_is_ppp_record(record) and record.get("free_text") for record in period_records):
        return period_records
    person_rows = timesheet.person_rows()
    pib_col = timesheet.label_columns[PIB_COLUMN_NAME]
    roster = [timesheet.ws.cell(row=row_idx, column=pib_col).value for row_idx in person_rows.values()]
    result = []
    for record in period_records:
        if _is_ppp_record(record) and record.get("free_text") and normalize_name(record["pib_raw"]) not in person_rows:
            name = roster_name_in_text(record["pib_raw"], roster)
            if name is None:
                continue
            record = {**record, "pib_raw": name}
        result.append(record)
    return result


def _on_duty_pay(value):
    """Чи клітинка Табеля - виплата людини на РВЗ: 30/70/100/170
    (PAYMENT_DUTY_CATEGORIES, ОБЛІК для виплат)."""
    return _is_number(value) and value in PAYMENT_DUTY_CATEGORIES


def checked_date_columns(timesheet, until=None):
    """[(колонка, дата)] Табеля, які звіряються з addons: з першої колонки-дати
    (останній день попереднього місяця, напр. 30.11) по until включно - дату,
    обрану на старті (рішення користувача 08.12.2026: дні після неї ще не
    настали чи не подані, і їх звіряти не треба). until None - усі дати."""
    return [(col_idx, date_value) for col_idx, date_value in timesheet.date_columns
            if until is None or date_value <= until]


def find_period_mismatches(timesheet, period_records, files_by_kind=None, without_bzvp=(), until=None):
    """Для кожної людини з Табеля - одна послідовна шкала очікуваних статусів
    з усіх її записів addons (_paint_timeline), звірена з фактичним статусом
    Табеля на кожну дату. Реальний випадок: book61 "ППД" 13.08-04.10, "ШП"
    03.10-06.10, "СЗЧ" з 06.10 колись давали два рядки звіту з датами, що
    перекривались; тепер це один рядок: ППД до 02.10 -> ШП 03.10-05.10 -> СЗЧ
    з 06.10 (до наступного статусу, напр. "Розп").

    Людина, якої немає в Табелі, не звіряється взагалі, без винятків: Табель
    вирішує, кого звіряти, а книги лише кажуть, що очікується для цих людей.
    Колись люди з давніми "СЗЧ" і "ВД", яких давно немає в Табелі, хибно
    потрапляли в mis_match.xlsx.

    Шкала одна на людину, навіть коли записи йдуть з кількох аркушів чи
    файлів (правила _paint_timeline діють через усі книги). Звіт розділено за
    файлами addons: кожна дата належить файлу, чий запис визначив очікуваний
    статус, і на кожен файл - окремий запис людини (один рядок на аркуші
    цього файлу, без повторів ПІБ).

    Повертає [{"source_file", "sources" ("файл: аркуш" цього файлу в тому
    порядку, як вони змінюють одне одного на шкалі - для колонки "Джерело"),
    "roster_pidrozdil" (ПІДРОЗДІЛ з Табеля), "roster_pib_raw", "addon_pib_raw",
    "dates": {date: (actual, expected)}, "misspelled" (записи файлу з іншим
    написанням ПІБ), ...}] - лише пари людина+файл, де є справжня розбіжність
    (_statuses_match - False), інше написання ПІБ чи відпустка без "Куди
    вибув".

    files_by_kind ({тип книги "book61"/"journal": назва серед звірених})
    вмикає й зворотну перевірку - для людей Табеля навіть без жодного запису в
    addons. Розбіжність "немає запису на аркуші ..." (на аркуші звіту
    відповідної книги) дає:
    - день зі статусом з ADDON_REQUIRED_SHEETS (відпустки - аркуш "ВП" book61,
      полон - аркуш "В полоні" ЦВС), якого не покриває жоден запис потрібного
      аркуша цієї книги - навіть якщо цей день покриває інша книга (запис
      іншого аркуша тієї самої книги покаже звичайна звірка). Реальний
      випадок: у Табелі полон, book61 показував свою розбіжність, а що в ЦВС
      людини на аркуші "В полоні" немає, не було видно ніде;
    - день зі статусом з ADDON_TRACKED_STATUSES, коли жодна книга нічого не
      каже (запис будь-якої книги звіряється звичайно, за всіма правилами).
    За числом у Табелі такий статус береться з Timesheet.statuses_behind_numbers,
    і саме він показується в розбіжності: 10 - лише вид оплати (рішення
    користувача).

    ППД у день прибуття "після 17.00" (Timesheet.after_hours_arrivals) ні
    звичайна, ні зворотна перевірка розбіжністю не вважають.

    Лікування після полону (book61 "ШП", рядок "після полону") каже, що до
    його "Дата вибуття" людина була в полоні: з першого звіреного дня чекається
    полон (_with_captivity_before_return).

    Журнал лікування - окрема шкала в обидва боки, на власному аркуші звіту
    (_treatment_timelines, _compare_with_treatment_journal): на решту перевірок
    він не впливає. Так само ОБЛІК ППП (_compare_with_ppp): статус з групи
    "ОБЛІК ППП: має бути запис" потребує запису ППП, а запис про алкоголь -
    "Задув." увесь місяць події; ПІБ з речень аркуша "РІЗНЕ" - за Табелем
    (_with_ppp_names).

    without_bzvp - люди Алф1 без запису про БЗВП
    (read_alf1_people_without_bzvp, з "source_file"): дні, коли така людина в
    Табелі на 30/70/100/170 (_on_duty_pay), - попередження "no_bzvp" на
    аркуші її книги (рішення користувача), як і відпустка без "Куди вибув".

    until - дата, обрана на старті: звіряються лише дні Табеля по неї включно
    (checked_date_columns), і відкритий період книги триває до неї."""
    person_rows = timesheet.person_rows()
    pib_col = timesheet.label_columns[PIB_COLUMN_NAME]
    date_columns = checked_date_columns(timesheet, until)
    # Timesheet гарантує хоча б одну колонку-дату, але until може бути
    # раніше за першу з них - тоді звіряти дати нема чого.
    last_date = date_columns[-1][1] if date_columns else until

    period_records = _with_ppp_names(period_records, timesheet)
    grouped = {}
    for record in period_records:
        grouped.setdefault(normalize_name(record["pib_raw"]), []).append(record)
    grouped = _attach_misspelled_records(grouped, person_rows)

    results = []
    files_by_kind = files_by_kind or {}
    ppp = _ppp_check(period_records, files_by_kind, last_date)
    required_targets = _status_targets(ADDON_REQUIRED_SHEETS, files_by_kind)
    tracked_targets = _status_targets(ADDON_TRACKED_STATUSES, files_by_kind)
    treatment_targets = _status_targets(
        {status: (ADDON_TREATMENT_JOURNAL_KIND, None) for status in status_options(ADDON_TREATMENT_JOURNAL_STATUS)},
        files_by_kind,
    )
    bzvp_by_person = {}
    for person in without_bzvp:
        bzvp_by_person.setdefault(normalize_name(person["pib_raw"]), person)
    people = set(grouped) | (set(person_rows) if files_by_kind else set()) | set(bzvp_by_person)
    for normalized in sorted(people):
        all_records = grouped.get(normalized, [])
        row_idx = person_rows.get(normalized)
        if row_idx is None:
            continue
        records = _with_captivity_before_return(
            [record for record in all_records if not _is_treatment_record(record) and not _is_ppp_record(record)],
            date_columns[0][1] if date_columns else None,
        )
        ppp_records = [record for record in all_records if _is_ppp_record(record)]
        timeline = _paint_timeline(records, date_columns, last_date)
        treatment_timelines = _treatment_timelines(
            [record for record in all_records if not _is_ppp_record(record)], date_columns, last_date,
        )
        roster_pib_raw = timesheet.ws.cell(row=row_idx, column=pib_col).value

        by_file = {}
        for col_idx, date_value in date_columns:
            record = timeline.get(date_value)
            actual = timesheet.ws.cell(row=row_idx, column=col_idx).value
            # Порожня клітинка - дата після останнього рапорту, яку apply_events
            # (content/oblik_timesheet.py) навмисно лишає порожньою. Даних ще
            # немає, тож і розбіжності немає.
            if actual is None:
                continue
            status = _status_behind(timesheet, row_idx, date_value, actual)
            if actual == PAYMENT_NOT_PAID_STATUS:
                # Не виплачувати - звіряється статус за ним, а не невідомо
                # чого (без рапортів) - день не звіряється, як і порожній.
                if status is None:
                    continue
                actual = status
            _compare_with_treatment_journal(
                by_file, treatment_timelines, treatment_targets, date_value, actual, status, roster_pib_raw,
            )
            _compare_with_ppp(by_file, ppp, ppp_records, date_value, actual, status, roster_pib_raw)
            # Цей ППД дає рапорт (прибуття "після 17.00"), а книги такого дня не
            # ведуть: період у них закінчується напередодні чи того самого дня.
            evening_arrival = (status == AFTER_HOURS_ARRIVAL_STATUS
                               and (row_idx, date_value) in timesheet.after_hours_arrivals)
            # Статус може мати обидва правила, кожне для своєї книги (полон:
            # ЦВС "В полоні" завжди, book61 "Алф2" - коли жодна книга нічого
            # не каже) - кожна книга показує свою розбіжність.
            missing = []
            required = _target_for(status, required_targets)
            if required:
                source_file, sheet = required
                if not (record and record["source_file"] == source_file) and not _covered_by_sheet(
                        records, source_file, sheet, date_value):
                    missing.append(required)
            if record is None and not evening_arrival:
                tracked = _target_for(status, tracked_targets)
                if tracked and not (required and tracked[0] == required[0]):
                    missing.append(tracked)
            for source_file, sheet in missing:
                entry = by_file.setdefault(source_file, {"dates": {}, "sources": [], "pib_raw": roster_pib_raw})
                entry["dates"][date_value] = (status, _NO_RECORD_LABEL.format(sheet=sheet))
                if f"{source_file}: {sheet}" not in entry["sources"]:
                    entry["sources"].append(f"{source_file}: {sheet}")
            if record is None:
                continue
            # "Розп" у книзі проти лікування чи відпустки за станом здоров'я в
            # Табелі - не розбіжність (STATUSES_OVER_ROZP). Сире значення
            # клітинки звіряє ADDON_TABLE_PRIORITY_STATUSES, а тут - статус за
            # нею: ШП в ОБЛІК для виплат буває "10_МЕД".
            accepted = (evening_arrival or _accepted_on_arrival_day(record, date_value, actual, status)
                        or _next_status_on_arrival_day(records, record, date_value, actual, status)
                        or _still_away_on_planned_return(records, date_value, actual, status)
                        or (record["status"] == VLK_STATUS and _is_leave(status))
                        or (record["status"] == ROZP_STATUS and status in STATUSES_OVER_ROZP))
            expected = actual if accepted else record["status"]
            entry = by_file.setdefault(record["source_file"], {"dates": {}, "sources": [], "pib_raw": record["pib_raw"]})
            entry["dates"][date_value] = (actual, expected)
            if record.get("destination_missing"):  # ВП без "Куди вибув" (addon_reader._vp_destination_flags)
                entry.setdefault("no_destination", set()).add(date_value)
            source = _record_source(record)
            if not entry["sources"] or entry["sources"][-1] != source:
                entry["sources"].append(source)

        # ПІБ, написане в книзі інакше (напр. з апострофом чи без), - теж
        # розбіжність: пара людина+книга потрапляє у звіт, навіть коли всі дати
        # збігаються (normalize_name людину зіставив).
        for record in all_records:
            if spelled_differently(record["pib_raw"], roster_pib_raw):
                entry = by_file.setdefault(record["source_file"], {"dates": {}, "sources": []})
                entry["pib_raw"] = record["pib_raw"]
                entry.setdefault("misspelled", []).append(record)
                source = _record_source(record)
                if source not in entry["sources"]:
                    entry["sources"].append(source)

        no_bzvp = bzvp_by_person.get(normalized)
        if no_bzvp is not None:
            duty_days = [date_value for col_idx, date_value in date_columns
                         if _on_duty_pay(timesheet.ws.cell(row=row_idx, column=col_idx).value)]
            if duty_days:
                entry = by_file.setdefault(no_bzvp["source_file"], {"dates": {}, "sources": [], "pib_raw": roster_pib_raw})
                entry["no_bzvp"] = duty_days
                entry["bzvp"] = no_bzvp["bzvp"]

        for source_file, entry in by_file.items():
            if not _has_something_to_show(entry["dates"], entry["pib_raw"], roster_pib_raw,
                                          entry.get("no_destination"), entry.get("no_bzvp")):
                continue
            results.append({
                "source_file": source_file,
                "sources": entry["sources"],
                "roster_pidrozdil": _roster_pidrozdil(timesheet, row_idx),
                "roster_pib_raw": roster_pib_raw,
                "addon_pib_raw": entry["pib_raw"],
                "dates": entry["dates"],
                # Дні відпустки без "Куди вибув" (аркуш "ВП") - звіт показує блакитним.
                "no_destination": sorted(entry.get("no_destination", ())),
                # Дні на 30/70/100/170 без БЗВП (аркуш "Алф1") і значення
                # клітинки "БЗВП" - теж блакитним.
                "no_bzvp": entry.get("no_bzvp", []),
                "bzvp": entry.get("bzvp"),
                # Записи книги з іншим написанням ПІБ - для таблиці ПІБ звіту.
                "misspelled": sorted(entry.get("misspelled", ()), key=lambda r: r["start_date"]),
                # Увесь рядок Табеля статусами (_shown_status): "dates" лишає
                # значення файлу для порівняння, а звіт показує ці. Дати, які
                # звіряються на аркуші іншої книги чи не звіряються зовсім, -
                # сірим.
                "tabel_values": {
                    date_value: _shown_status(
                        timesheet, row_idx, date_value, timesheet.ws.cell(row=row_idx, column=col_idx).value,
                    )
                    for col_idx, date_value in date_columns
                },
            })
    return results


def _has_something_to_show(dates, addon_pib_raw, roster_pib_raw, *warning_days):
    """Пара людина+файл потрапляє в mis_match.xlsx: розбіжність статусу, інше
    написання ПІБ чи дні з попередженням (warning_days: відпустка без "Куди
    вибув", без БЗВП на 30/70/100/170)."""
    return (not all(_statuses_match(expected, actual) for actual, expected in dates.values())
            or spelled_differently(addon_pib_raw, roster_pib_raw)
            or any(warning_days))


def _ignored_periods(record, ignore_list, kind_by_file):
    """[(початок, кінець)] з ignore_list (constants.ADDON_MISMATCH_IGNORE_LIST)
    для людини й книги запису record: тип книги (kind_by_file - {ім'я файлу:
    тип з ADDON_BOOK_KINDS}) той самий, а ПІБ - як в ОБЛІК чи як у книзі."""
    kind = kind_by_file.get(record["source_file"])
    names = {normalize_name(record["roster_pib_raw"]), normalize_name(record["addon_pib_raw"])}
    return [(start, end) for book_kind, pib_raw, start, end in ignore_list
            if book_kind == kind and normalize_name(pib_raw) in names]


def drop_ignored_dates(period_mismatches, ignore_list, kind_by_file):
    """Записи find_period_mismatches без дат, які користувач сказав не
    показувати (таблиця "Ігнорування розбіжностей" НАЛАШТУВАННЯ.xlsx). Такі дати звіт показує
    сірим, як не звірені, а запис, якому після цього нічого показати,
    випадає зовсім. Інше написання ПІБ від дат не залежить і лишається."""
    kept = []
    for record in period_mismatches:
        periods = _ignored_periods(record, ignore_list, kind_by_file)
        if periods:
            def ignored(date_value):
                return any(start <= date_value <= end for start, end in periods)

            record = {
                **record,
                "dates": {date_value: pair for date_value, pair in record["dates"].items() if not ignored(date_value)},
                "no_destination": [date_value for date_value in record.get("no_destination", ())
                                   if not ignored(date_value)],
                "no_bzvp": [date_value for date_value in record.get("no_bzvp", ()) if not ignored(date_value)],
            }
            if not _has_something_to_show(record["dates"], record["addon_pib_raw"], record["roster_pib_raw"],
                                          record["no_destination"], record["no_bzvp"]):
                continue
        kept.append(record)
    return kept


RANK_COLUMN_NAME = "ЗВАННЯ"
POSITION_COLUMN_NAME = "ПОСАДА"


def _label_for_compare(value):
    """Звання чи посада для порівняння: регістр, зайві пробіли й пробіли
    навколо дефіса не важать ("Штаб - сержант" - те саме, що "штаб-сержант")."""
    text = " ".join(str(value if value is not None else "").split()).lower()
    return re.sub(r"\s*[-–—]\s*", "-", text)


def _alf1_mismatches(timesheet, people, column_name, key):
    """Люди Табеля, у яких колонка column_name (ЗВАННЯ, ПОСАДА) не така, як на
    Алф1 book61 (people - [{"pib_raw", key, "source_file"}]). Людина, якої на
    Алф1 немає (вибула - Алф2, чи ПІБ написано інакше), не звіряється; з
    кількох рядків Алф1 досить збігу одного. Табель без колонки - [].
    Повертає [{"source_file", "roster_pidrozdil", "roster_pib_raw",
    "roster_<key>", "addon_<key>"}] у порядку рядків Табеля."""
    column = timesheet.label_columns.get(column_name)
    if column is None:
        return []
    by_person = {}
    for person in people:
        by_person.setdefault(normalize_name(person["pib_raw"]), []).append(person)
    pib_col = timesheet.label_columns[PIB_COLUMN_NAME]
    mismatches = []
    for normalized, row_idx in timesheet.person_rows().items():
        book_rows = by_person.get(normalized)
        if not book_rows:
            continue
        roster_value = timesheet.ws.cell(row=row_idx, column=column).value
        if any(_label_for_compare(person[key]) == _label_for_compare(roster_value) for person in book_rows):
            continue
        mismatches.append({
            "source_file": book_rows[0]["source_file"],
            "roster_pidrozdil": _roster_pidrozdil(timesheet, row_idx),
            "roster_pib_raw": timesheet.ws.cell(row=row_idx, column=pib_col).value,
            f"roster_{key}": roster_value,
            f"addon_{key}": book_rows[0][key],
        })
    return mismatches


def find_rank_mismatches(timesheet, ranks):
    """Люди Табеля, чиє ЗВАННЯ не таке, як "Звання" на Алф1 book61 (рішення
    користувача; ranks - read_alf1_ranks із "source_file"): записи
    _alf1_mismatches з "roster_rank", "addon_rank"."""
    return _alf1_mismatches(timesheet, ranks, RANK_COLUMN_NAME, "rank")


def find_position_mismatches(timesheet, positions):
    """Люди Табеля, чия ПОСАДА не така, як "Посада" на Алф1 book61 (рішення
    користувача; positions - read_alf1_positions із "source_file"): записи
    _alf1_mismatches з "roster_position", "addon_position". Рядків Алф1 з "не
    прийняв посаду" тут немає (read_alf1_positions); інша порожня посада на
    Алф1 проти посади в ОБЛІК - невідповідність."""
    return _alf1_mismatches(timesheet, positions, POSITION_COLUMN_NAME, "position")


def is_warning_only(record):
    """Запис find_period_mismatches - лише попередження, а не помилка (у
    терміналі жовтим): усі статуси збігаються, ПІБ написано так само, а
    зауваження - лише відпустка без "Куди вибув" (no_destination) чи дні без
    БЗВП на 30/70/100/170 (no_bzvp)."""
    return (
        bool(record.get("no_destination") or record.get("no_bzvp"))
        and all(_statuses_match(expected, actual) for actual, expected in record["dates"].values())
        and not spelled_differently(record["roster_pib_raw"], record["addon_pib_raw"])
    )


def only_names_differ(record):
    """Запис find_period_mismatches - лише інше написання ПІБ: дати збігаються,
    тож у звіті він тільки в таблиці ПІБ, а в таблиці за датами йому нема що
    показати."""
    return (
        bool(record.get("misspelled"))
        and not record.get("no_destination")
        and not record.get("no_bzvp")
        and all(_statuses_match(expected, actual) for actual, expected in record["dates"].values())
    )


def _roster_pidrozdil(timesheet, row_idx):
    """ПІДРОЗДІЛ людини з Табеля або None, якщо такої колонки немає."""
    pidrozdil_col = timesheet.label_columns.get("ПІДРОЗДІЛ")
    return timesheet.ws.cell(row=row_idx, column=pidrozdil_col).value if pidrozdil_col else None


def unmapped_people_in_roster(timesheet, unmapped_people):
    """Ті з read_unmapped_alf2_people (content/addon_reader.py), хто є в
    Табелі: як і в find_period_mismatches, кого немає в Табелі, той з
    addons не звіряється взагалі, навіть як застереження. Кожна людина - один
    раз (на Алф2 буває кілька рядків з тим самим ПІБ, а ПІБ у звіті не
    повторюються), разом з її ПІДРОЗДІЛОМ з Табеля ("roster_pidrozdil")."""
    person_rows = timesheet.person_rows()
    kept = {}
    for person in unmapped_people:
        normalized = normalize_name(person["pib_raw"])
        if normalized in person_rows and normalized not in kept:
            kept[normalized] = {**person, "roster_pidrozdil": _roster_pidrozdil(timesheet, person_rows[normalized])}
    return list(kept.values())


_UNMAPPED_WARNING_HEADERS = ["Підрозділ", "ПІБ (book61)", "Статус в Алф2 (book61)", "Примітка"]
_UNMAPPED_WARNING_COLUMN_WIDTHS = (26, 30, 24, 70)


_NO_DESTINATION_NOTE = "; ВП: не вказано «Куди вибув»"


def _no_bzvp_note(record):
    """Примітка "Джерело" для днів без БЗВП: що саме пише клітинка "БЗВП"
    на Алф1 ("Немає", "потребує") чи що вона порожня."""
    value = " ".join(str(record.get("bzvp") or "").split())
    written = f"«{value}»" if re.search(r"\w", value) else "не вказано"
    return f"{record['source_file']}: Алф1 - БЗВП: {written}"


def _source_label(record):
    """Колонка "Джерело": "book61: ППД -> book61: ШП -> book61: СЗЧ" (і
    примітки про відпустку без "Куди вибув" та про БЗВП, якщо є)."""
    label = " -> ".join(record["sources"])
    if record.get("no_destination"):
        label += _NO_DESTINATION_NOTE
    if record.get("no_bzvp"):
        label = "; ".join(part for part in (label, _no_bzvp_note(record)) if part)
    return label


def _warning_days(record):
    """Дні з попередженням (блакитні): відпустка без "Куди вибув" чи без БЗВП на
    30/70/100/170."""
    return {*record.get("no_destination", ()), *record.get("no_bzvp", ())}


def _write_period_mismatch_rows(ws, records, start_row, date_col_by_date):
    current_row = start_row
    for record in records:
        row_a, row_b = current_row, current_row + 1
        ws.cell(row=row_a, column=1, value="Табель (ОБЛІК.xlsx)")
        ws.cell(row=row_b, column=1, value=_source_label(record))

        ws.cell(row=row_a, column=2, value=_display_value(record["roster_pidrozdil"]))
        ws.merge_cells(start_row=row_a, start_column=2, end_row=row_b, end_column=2)

        roster_display = _display_value(record["roster_pib_raw"])
        addon_display = _display_value(record["addon_pib_raw"])
        cell_a = ws.cell(row=row_a, column=3, value=roster_display)
        if not spelled_differently(record["roster_pib_raw"], record["addon_pib_raw"]):
            ws.merge_cells(start_row=row_a, start_column=3, end_row=row_b, end_column=3)
            cell_a.fill = MATCH_FILL
        else:
            cell_a.fill = MISMATCH_FILL
            ws.cell(row=row_b, column=3, value=addon_display).fill = MISMATCH_FILL

        warning_days = _warning_days(record)
        for date_value, col_idx in date_col_by_date.items():
            if date_value not in record["dates"]:
                # Рядок без розривів: дата, яку звіряє інша книга (її аркуш) чи
                # жодна, показує значення Табеля сірим, як "не звірялось" у
                # звіті Відомості РОП/ВОП. День без БЗВП на 30/70/100/170 -
                # блакитним.
                cell = ws.cell(row=row_a, column=col_idx,
                               value=_display_value(record.get("tabel_values", {}).get(date_value)))
                ws.merge_cells(start_row=row_a, start_column=col_idx, end_row=row_b, end_column=col_idx)
                cell.fill = WARNING_FILL if date_value in warning_days else NOT_COMPARED_FILL
                continue
            actual, expected = record["dates"][date_value]
            shown = record.get("tabel_values", {}).get(date_value, actual)
            cell_actual = ws.cell(row=row_a, column=col_idx, value=_display_value(shown))
            if date_value in warning_days and _statuses_match(expected, actual):
                # Статус збігся, але є попередження (відпустка без "Куди
                # вибув", немає БЗВП) - лише блакитним, без тексту (жовта
                # розбіжність статусу того ж дня має перевагу).
                ws.merge_cells(start_row=row_a, start_column=col_idx, end_row=row_b, end_column=col_idx)
                cell_actual.fill = WARNING_FILL
            elif _statuses_match(expected, actual):
                ws.merge_cells(start_row=row_a, start_column=col_idx, end_row=row_b, end_column=col_idx)
                cell_actual.fill = MATCH_FILL
            else:
                cell_actual.fill = MISMATCH_FILL
                ws.cell(row=row_b, column=col_idx, value=_display_value(_shown_expected(expected))).fill = MISMATCH_FILL

        for row in (row_a, row_b):
            ws.row_dimensions[row].height = 20
        current_row += 2
    return current_row


_IGNORE_COL, _FIRST_DATE_COL = 4, 5  # таблиці за датами
_UNMAPPED_SHEET_TITLE = "Застереження"
_SHEET_TITLE_FORBIDDEN_RE = re.compile(r"[\[\]:*?/\\]")
_SHEET_TITLE_MAX_LENGTH = 31


def _sheet_title(name, used):
    """Назва аркуша з імені файлу addons за правилами Excel: без []:*?/\\, не
    довше 31 символу й унікальна в книзі (used - уже зайняті, у нижньому
    регістрі)."""
    base = _SHEET_TITLE_FORBIDDEN_RE.sub("_", str(name)).strip() or "addon"
    title = base[:_SHEET_TITLE_MAX_LENGTH]
    number = 1
    while title.lower() in used:
        number += 1
        suffix = f" ({number})"
        title = base[:_SHEET_TITLE_MAX_LENGTH - len(suffix)] + suffix
    used.add(title.lower())
    return title


# ---------------------------------------------------------------- текст тим, хто веде книги

_BOOK_MESSAGE_HEADER = "Книга «{book}»: внесіть або виправте, будь ласка, записи:"
_STALE_NOTE = ("Книгу збережено {saved:%d.%m.%Y}: записів за пізніші дні в ній може ще не бути - покладіть свіжу в "
               "resources/addons.")


def _mismatch_days(record):
    """Дні запису, що не збігаються з книгою чи з попередженням."""
    days = {day for day, (actual, expected) in record["dates"].items() if not _statuses_match(expected, actual)}
    return days | _warning_days(record)


def _record_request(label):
    """Що внести - з мітки: "немає запису на аркуші ШП" -> "внести запис на
    аркуш ШП". У журналі лікування аркуш не важить."""
    where = "" if label == _NO_TREATMENT_RECORD_LABEL else _without_last_record(label)[len("немає запису"):]
    return f"внести запис{where.replace(' на аркуші ', ' на аркуш ')}"


def _without_last_record(expected):
    """Мітка без дати останнього запису книги (_PPP_LAST_RECORD_NOTE)."""
    note = _PPP_LAST_RECORD_NOTE.partition("{")[0]
    return expected.split(note)[0] if isinstance(expected, str) else expected


def _record_requests(record):
    """[(дні, прохання)] одного запису find_period_mismatches - що виправити
    чи внести в книзі, якщо ОБЛІК правильний."""
    requests = []
    if spelled_differently(record["roster_pib_raw"], record["addon_pib_raw"]):
        issue = _wrong_pib_issue(record["roster_pib_raw"], record["addon_pib_raw"])
        requests.append(((), f"{issue} (записано {record['addon_pib_raw']})"))
    pairs = {}
    for day, (actual, expected) in sorted(record["dates"].items()):
        if _statuses_match(expected, actual):
            continue
        actual = record.get("tabel_values", {}).get(day, actual)
        expected = _shown_expected(expected)
        key = (_normalize_for_compare(actual), _normalize_for_compare(_without_last_record(expected)))
        pairs.setdefault(key, (actual, expected, []))[2].append(day)
    for actual, expected, days in pairs.values():
        if isinstance(expected, str) and expected.startswith("немає запису"):
            text = f"{_display_value(actual)} за {day_ranges(days)} - {_record_request(expected)}"
        else:
            text = f"{day_ranges(days)} - {_display_value(expected)} виправити на {_display_value(actual)}"
        requests.append((days, text))
    for key, text in (("no_destination", "відпустка {days} - вписати «Куди вибув»"),
                      ("no_bzvp", "{days} отримує як той, хто пройшов БЗВП, - вписати дату БЗВП на аркуші «Алф1»")):
        days = record.get(key)
        if days:
            requests.append((days, text.format(days=day_ranges(days))))
    return requests


def _alf1_request(word, written, right):
    """Що виправити в посаді чи званні аркуша «Алф1»: порожня сторона - словами,
    а не прочерком."""
    if is_empty(written):
        return f"аркуш «Алф1», {word}: вписати {_display_value(right)}"
    if is_empty(right):
        return f"аркуш «Алф1», {word}: {_display_value(written)}, а в обліку не вказано"
    return f"аркуш «Алф1», {word}: {_display_value(written)} виправити на {_display_value(right)}"


def _book_entries(records, alf1_records, saved):
    """Записи тексту тим, хто веде книгу (compose_message): records - записи
    періодів, alf1_records - {_Alf1Table: записи}. saved - день, коли книгу
    зберегли: прохань лише про пізніші дні немає, у ній їх ще може не бути."""
    entries = [
        (record["roster_pidrozdil"], record["roster_pib_raw"],
         [text for days, text in _record_requests(record) if not (days and saved and min(days) > saved)])
        for record in records
    ]
    for table, found in alf1_records.items():
        word = "звання" if table is _RANKS_TABLE else "посада"
        entries += [
            (record["roster_pidrozdil"], record["roster_pib_raw"],
             [_alf1_request(word, record[f"addon_{table.key}"], record[f"roster_{table.key}"])])
            for record in found
        ]
    return entries


def write_addon_mismatch_report(period_mismatches, unmapped_people, output_path, source_files=(), rank_mismatches=(),
                                position_mismatches=(), checks_by_file=None, saved_on=None, book_names=None):
    """Будує output_path (mis_match.xlsx): окремий аркуш на кожен файл addons
    (назва аркуша - ім'я файлу, записи - за "source_file") з розбіжностями
    періодів у стилі "Розбіжності БЧС" (mis_match.xlsx) - по два рядки, розбіжність
    червоним, і таблиця "Невідповідності ПІБ" (_write_period_sheet).
    source_files - усі звірені файли, у їхньому порядку йдуть аркуші; файл без
    розбіжностей аркуша не отримує. Якщо є нерозпізнаний статус Алф2 ("самостріл"),
    додається окремий аркуш "Застереження" (текстом, а не за датами;
    read_unmapped_alf2_people). rank_mismatches (find_rank_mismatches) і
    position_mismatches (find_position_mismatches) - таблиці "Невідповідності
    звання" і "Невідповідності посади" на аркуші своєї книги.

    Після ПІБ - "Ігнорувати" (content/ignore_marks.py; checks_by_file -
    {файл: ключ звірки в "Ігнорування розбіжностей"}), під таблицями - текст
    тому, хто веде книгу (book_names - {файл: назва книги}); saved_on -
    {файл: день, коли книгу зберегли}.

    Аркуші пишуться в спільний output_path (content/mismatch_workbook.py):
    аркуші інших звірок лишаються, старі аркуші addons замінюються.

    Повертає output_path або None, якщо показувати нічого (ні розбіжностей,
    ні попереджень) - як і write_mismatch_report."""
    if not period_mismatches and not unmapped_people and not rank_mismatches and not position_mismatches:
        return drop_own_sheets(output_path, owns_addon)

    by_file = {source_file: [] for source_file in source_files}
    for record in period_mismatches:
        by_file.setdefault(record["source_file"], []).append(record)
    alf1_by_file = {}
    for table, records in ((_RANKS_TABLE, rank_mismatches), (_POSITIONS_TABLE, position_mismatches)):
        for record in records:
            by_file.setdefault(record["source_file"], [])
            alf1_by_file.setdefault(record["source_file"], {}).setdefault(table, []).append(record)

    wb = open_report_book(output_path, owns_addon)
    used_titles = used_sheet_titles(wb)
    for source_file, records in by_file.items():
        if records or source_file in alf1_by_file:  # файл без розбіжностей - без аркуша
            _write_period_sheet(wb.create_sheet(_sheet_title(source_file, used_titles)), records,
                                alf1_by_file.get(source_file, {}), (checks_by_file or {}).get(source_file),
                                (saved_on or {}).get(source_file), (book_names or {}).get(source_file, source_file))

    if unmapped_people:
        _write_unmapped_sheet(wb.create_sheet(_sheet_title(_UNMAPPED_SHEET_TITLE, used_titles)), unmapped_people)

    return save_report_book(wb, output_path)


_NAMES_TABLE_TITLE = "Невідповідності ПІБ"
_NAMES_TABLE_HEADERS = ["Джерело", "Підрозділ", "ПІБ в ОБЛІК", "ПІБ у файлі", "Період у файлі"]


def _period_text(record):
    end = f"{record['end_date']:%d.%m.%Y}" if record.get("end_date") else "не вказано"
    return f"{record['start_date']:%d.%m.%Y} - {end}"


def _write_names_table(ws, records, start_row):
    """Таблиця "Невідповідності ПІБ": рядок на кожен запис файлу з іншим
    написанням (у людини їх буває кілька, і з різними помилками), щоб у файлі
    було видно, що саме виправити. Такі люди часто є в книзі лише під іншим
    написанням, тож ці записи звіряються за датами як звичайні."""
    title = ws.cell(row=start_row, column=1, value=_NAMES_TABLE_TITLE)
    ws.merge_cells(start_row=start_row, start_column=1, end_row=start_row, end_column=len(_NAMES_TABLE_HEADERS))
    for cell in (title, *(ws.cell(row=start_row + 1, column=col, value=header)
                          for col, header in enumerate(_NAMES_TABLE_HEADERS, start=1))):
        cell.font = _HEADER_FONT
        cell.fill = _HEADER_FILL
        cell.alignment = _HEADER_ALIGNMENT
        cell.border = _BORDER

    row = start_row + 2
    for record in records:
        for misspelled in record["misspelled"]:
            values = (f"{_book_label(misspelled)}: {misspelled['source_sheet']}", _display_value(record["roster_pidrozdil"]),
                      record["roster_pib_raw"], misspelled["pib_raw"], _period_text(misspelled))
            for col, value in enumerate(values, start=1):
                cell = ws.cell(row=row, column=col, value=value)
                cell.font = _FONT
                cell.alignment = PIB_ALIGNMENT if col in (3, 4) else _CENTER
                cell.border = _BORDER
            ws.cell(row=row, column=3).fill = MATCH_FILL
            ws.cell(row=row, column=4).fill = MISMATCH_FILL
            ws.row_dimensions[row].height = 20
            ignore_marks.note_person(ws, row, record["roster_pib_raw"])
            row += 1
    ws.column_dimensions["D"].width = pib_column_width(
        [misspelled["pib_raw"] for record in records for misspelled in record["misspelled"]]
    )
    ws.column_dimensions["E"].width = 24
    add_filter(ws, start_row + 1, row - 1, len(_NAMES_TABLE_HEADERS))
    return row


class _Alf1Table(NamedTuple):
    """Таблиця звірки колонки Табеля з Алф1 book61 на аркуші книги (під
    таблицею за датами): значення книги - червоним,
    як і в таблиці ПІБ."""
    title: str
    roster_header: str
    addon_header: str
    key: str  # записи _alf1_mismatches: "roster_<key>", "addon_<key>"
    width: int  # ширина колонок значень
    wrap: bool  # довгий текст (посада) переноситься в межах колонки


_RANKS_TABLE = _Alf1Table("Невідповідності звання", "Звання в ОБЛІК", "Звання у файлі", "rank", 22, False)
_POSITIONS_TABLE = _Alf1Table("Невідповідності посади", "Посада в ОБЛІК", "Посада у файлі", "position", 34, True)
_ALF1_TABLES = (_RANKS_TABLE, _POSITIONS_TABLE)
_ALF1_SOURCE = "{source_file}: Алф1"
_ALF1_WRAPPED = Alignment(horizontal="center", vertical="center", wrap_text=True)
# Скільки літер шрифту звіту (14 пт) вміщає одиниця ширини колонки Excel.
_CHARS_PER_WIDTH = 0.75


def _write_alf1_table(ws, table, records, start_row):
    """Таблиця table (_Alf1Table) з записів records. Повертає перший вільний рядок."""
    headers = ["Джерело", "Підрозділ", "ПІБ", table.roster_header, table.addon_header]
    title = ws.cell(row=start_row, column=1, value=table.title)
    ws.merge_cells(start_row=start_row, start_column=1, end_row=start_row, end_column=len(headers))
    for cell in (title, *(ws.cell(row=start_row + 1, column=col, value=header)
                          for col, header in enumerate(headers, start=1))):
        cell.font = _HEADER_FONT
        cell.fill = _HEADER_FILL
        cell.alignment = _HEADER_ALIGNMENT
        cell.border = _BORDER

    row = start_row + 2
    for record in records:
        values = (_ALF1_SOURCE.format(source_file=record["source_file"]), _display_value(record["roster_pidrozdil"]),
                  record["roster_pib_raw"], _display_value(record[f"roster_{table.key}"]),
                  _display_value(record[f"addon_{table.key}"]))
        for col, value in enumerate(values, start=1):
            cell = ws.cell(row=row, column=col, value=value)
            cell.font = _FONT
            cell.alignment = PIB_ALIGNMENT if col == 3 else (_ALF1_WRAPPED if table.wrap and col > 3 else _CENTER)
            cell.border = _BORDER
        ws.cell(row=row, column=4).fill = MATCH_FILL
        ws.cell(row=row, column=5).fill = MISMATCH_FILL
        lines = max(math.ceil(len(str(value)) / (table.width * _CHARS_PER_WIDTH)) for value in values[3:]) if table.wrap else 1
        ws.row_dimensions[row].height = max(20, 19 * lines)
        ignore_marks.note_person(ws, row, record["roster_pib_raw"])
        row += 1
    for letter in ("D", "E"):
        ws.column_dimensions[letter].width = max(ws.column_dimensions[letter].width or 0, table.width)
    add_filter(ws, start_row + 1, row - 1, len(headers))
    return row


def _write_period_sheet(ws, records, alf1_records=None, check=None, saved=None, book=""):
    """Аркуш одного файлу addons: таблиця за датами (_write_period_table), під
    нею "Невідповідності ПІБ" (_write_names_table), "Невідповідності звання" і
    "Невідповідності посади" (alf1_records - {_Alf1Table: записи};
    _write_alf1_table), якщо вони є. Люди, у яких різниться лише написання
    ПІБ, є тільки в другій. Під таблицями - текст тому, хто веде книгу."""
    alf1_records = alf1_records or {}
    period_records = [record for record in records if not only_names_differ(record)]
    named_records = [record for record in records if record.get("misspelled")]
    label_records = [record for table in _ALF1_TABLES for record in alf1_records.get(table, ())]
    next_row = 1
    if period_records:
        next_row = _write_period_table(ws, period_records, check) + 1
    if named_records:
        next_row = _write_names_table(ws, named_records, next_row) + 1
    for table in _ALF1_TABLES:
        if alf1_records.get(table):
            next_row = _write_alf1_table(ws, table, alf1_records[table], next_row) + 1

    source_widths = [len(_source_label(record)) + 2 for record in period_records]
    name_sources = [f"{_book_label(spelled)}: {spelled['source_sheet']}" for record in named_records
                    for spelled in record["misspelled"]]
    label_sources = [_ALF1_SOURCE.format(source_file=record["source_file"]) for record in label_records]
    ws.column_dimensions["A"].width = max([30] + source_widths + [len(source) + 2 for source in name_sources + label_sources])
    ws.column_dimensions["B"].width = 26
    ws.column_dimensions["C"].width = pib_column_width(
        [record["roster_pib_raw"] for record in (*records, *label_records)]
        + [record["addon_pib_raw"] for record in period_records]
    )

    if saved and any(day > saved for record in period_records for day in _mismatch_days(record)):
        ws.cell(row=next_row, column=1, value=_STALE_NOTE.format(saved=saved)).font = HINT_FONT
        next_row += 2
    entries = _book_entries(records, alf1_records, saved)
    write_message(ws, next_row, compose_message(entries, _BOOK_MESSAGE_HEADER.format(book=book)))
    ignore_marks.note_message(ws, next_row, people_in(entries))


def _write_period_table(ws, records, check=None):
    """Таблиця за датами: Джерело/Підрозділ/ПІБ/Ігнорувати і колонка на кожну
    дату записів (_write_period_mismatch_rows). Повертає перший вільний
    рядок."""
    all_dates = sorted({date_value for record in records for date_value in (*record["dates"], *_warning_days(record))})

    date_headers = [datetime.combine(d, datetime.min.time()) for d in all_dates]
    headers = ["Джерело", "Підрозділ", "ПІБ", ignore_marks.HEADER] + date_headers
    for col_idx, value in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=col_idx, value=value)
        cell.font = _HEADER_FONT
        cell.fill = _HEADER_FILL
        cell.alignment = _HEADER_ALIGNMENT
        cell.border = _BORDER
        if isinstance(value, datetime):
            cell.number_format = DATE_NUMBER_FORMAT
    ws.freeze_panes = "A2"
    ws.row_dimensions[1].height = 45

    date_col_by_date = {d: idx for idx, d in enumerate(all_dates, start=_FIRST_DATE_COL)}
    next_row = _write_period_mismatch_rows(ws, records, 2, date_col_by_date)
    add_filter(ws, 1, next_row - 1, len(headers))

    for row in range(2, next_row):
        for col_idx in range(1, len(headers) + 1):
            cell = ws.cell(row=row, column=col_idx)
            cell.font = _FONT
            cell.alignment = PIB_ALIGNMENT if col_idx == 3 else _CENTER
            cell.border = _BORDER

    for index, record in enumerate(records):
        ignore_marks.add_choice(ws, 2 + 2 * index, _IGNORE_COL, name=record["roster_pib_raw"], check=check,
                                days=_mismatch_days(record) or set(record["dates"]), rows=2)

    ws.column_dimensions[get_column_letter(_IGNORE_COL)].width = ignore_marks.WIDTH
    for col_idx in range(_FIRST_DATE_COL, len(headers) + 1):
        ws.column_dimensions[get_column_letter(col_idx)].width = 24
    return next_row


def _write_unmapped_sheet(warn_ws, unmapped_people):
    for col_idx, value in enumerate(_UNMAPPED_WARNING_HEADERS, start=1):
        cell = warn_ws.cell(row=1, column=col_idx, value=value)
        cell.font = _HEADER_FONT
        cell.fill = _HEADER_FILL
        cell.alignment = _HEADER_ALIGNMENT
        cell.border = _BORDER
    warn_ws.freeze_panes = "A2"
    warn_row = 2
    for person in unmapped_people:
        warn_ws.cell(row=warn_row, column=1, value=_display_value(person["roster_pidrozdil"]))
        warn_ws.cell(row=warn_row, column=2, value=person["pib_raw"])
        warn_ws.cell(row=warn_row, column=3, value=person["alf2_status"])
        warn_ws.cell(row=warn_row, column=4, value=(
            "Статус book61 (Алф2) не зіставлено з жодним статусом ОБЛІК у довіднику - перевірити вручну."
        ))
        ignore_marks.note_person(warn_ws, warn_row, person["pib_raw"])
        warn_row += 1
    add_filter(warn_ws, 1, warn_row - 1, len(_UNMAPPED_WARNING_HEADERS))
    for row in range(2, warn_row):
        for col_idx in range(1, len(_UNMAPPED_WARNING_HEADERS) + 1):
            cell = warn_ws.cell(row=row, column=col_idx)
            cell.font = _FONT
            cell.alignment = _CENTER
            cell.border = _BORDER
    for col_idx, width in enumerate(_UNMAPPED_WARNING_COLUMN_WIDTHS, start=1):
        warn_ws.column_dimensions[get_column_letter(col_idx)].width = width
