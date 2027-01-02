"""Перевірка ОБЛІК для виплат перед здачею: виплати, яких фінчастина не прийме
(рішення користувача 22.12.2026). Реальний випадок: ОБЛІК за листопад здано, а
фінчастина відхилила 10 тис. людям, що "не займають жодної посади" чи
"виведені у розпорядження", і всю виплату людині, якій "призупинена виплата
грошового забезпечення у зв'язку з довготривалим лікуванням".

Три правила, кожне - на кожен день ОБЛІК для виплат з першої колонки-дати по
дату, обрану на старті:

1. Не на посаді - 10 тис. не платимо. Значення клітинки з групи "Виплата 10
   тис.: лише на посаді" (PAYMENT_POSITION_REQUIRED_VALUES; типово 10 і
   10_МЕД), а людина цього дня не на посаді за book61
   (content/addon_reader.py::read_no_position_periods: "Алф1" - "Не прийняв
   посаду" чи порожня посада, "Алф2" - виведений у розпорядження).
   Новоприбулі (статус за 10 - з колонки "Якщо підрозділ не уточнив":
   НОВ, Адап, БЗВП) - окремим розділом (NEW_ARRIVAL_RULE): за рішенням
   користувача 22.12.2026 їм 10 тис. платять, лише коли вони вже на посаді
   (не ТВО) і проходять підготовку в нашій частині; інакше статус - РРез
   (резерв) чи Навч (навчання).

2. Лікування понад PAYMENT_LONG_TREATMENT_MONTHS (4) місяці - лише доки діє
   строк за ВЛК. Значення - виплата (число чи категорія на кшталт 10_МЕД,
   100_БПШП), а статус за ним - з групи "Лікування: понад 4 місяці потрібна
   ВЛК" (PAYMENT_LONG_TREATMENT_STATUSES). Лікування без перерви
   (_treatment_start) почалося понад 4 місяці тому, а висновок ВЛК (book61,
   ЦВС) "потребує тривалого лікування протягом N днів" (content/vlk_decision.py)
   цей день не покриває: строк - N днів від дня висновку, включно, і дні самої
   ВЛК перед ним (_merged_conclusions). Рішення користувача 25.12.2026; до
   нього вистачало будь-якої ВЛК цього чи минулого місяця. Реальні випадки:
   ВЛК 28.11-16.12 дала 60 днів - виплата по 14.02 включно, і 30.11 теж; ВЛК
   29.07 дала 120 днів - з 27.11 виплати вже немає; ВЛК 01.10 "не придатний"
   - за листопад фінчастина виплату зупинила.

3. 100 тис. на такому лікуванні (100_БПШП, 100_ВПБП, 100_ДТЛ) - лише після
   поранення; лікування через хворобу - 10_МЕД (рішення користувача
   25.12.2026). Що це не поранення, мають прямо казати книги
   (_not_wound_evidence): не кажуть нічого чи хоч десь записано поранення -
   виплата лишається. Рахується й поранення до цього лікування, якщо
   перерви між ними короткі (_wounded_before): його наслідки лікують місяцями,
   а книги пишуть тоді "соматика" (реальний випадок: бойова травма коліна в січні, операція
   в травні, у грудні - відпустка після поранення).

Знайдене - на аркуші mis_match.xlsx "Виплати - посада і ВЛК" і рядком у
терміналі. Правило 1 - лише попередження (рішення користувача
22.12.2026): що поставити замість виплати, знає лише людина. Дні правила 2
ОБЛІК для виплат пише "НеВип" - не виплачувати (рішення користувача
23.12.2026), дні правила 3 - 10_МЕД (correct_payments). Людей і дні, яких не
показувати, - таблиця "Ігнорування розбіжностей" НАЛАШТУВАННЯ.xlsx
(PAYMENT_RULES_IGNORE_LIST); туди пише й колонка "Ігнорувати" цього аркуша
(content/ignore_marks.py)."""

import calendar
from datetime import date, timedelta

from constants import (
    ADDON_NON_COMBAT_TREATMENT_STATUS,
    LEAVE_STATUSES,
    PAYMENT_LONG_TREATMENT_MONTHS,
    PAYMENT_LONG_TREATMENT_STATUSES,
    PAYMENT_NOT_PAID_STATUS,
    PAYMENT_POSITION_REQUIRED_VALUES,
    PAYMENT_RULES_IGNORE_KEY,
    PAYMENT_SOMATIC_TREATMENT_VALUE,
    PAYMENT_STATUS_CONVERSIONS,
    PAYMENT_STATUS_FALLBACKS,
    PIB_COLUMN_NAME,
    ROZP_STATUS,
    VLK_STATUS,
)
from content import ignore_marks
from content.addon_mismatch_checker import (
    _is_payment_category_value,
    _payment_converted_forms,
    _period_end,
    _roster_pidrozdil,
    _status_behind,
    checked_date_columns,
    roster_name_finder,
    status_options,
)
from content.mismatch_workbook import (
    PAYMENT_RULES_SHEET_TITLE,
    drop_own_sheets,
    open_report_book,
    owns_title,
    save_report_book,
)
from content.oblik_timesheet import _paint, normalize_name
from content.payment_mismatch_checker import _display_value, _normalize_for_compare
from content.status_names import to_display
from content.report_pib_column import pib_column_width
from content.unit_check_sheet import (
    MISMATCH_FILL,
    WARNING_FILL,
    day_ranges,
    finish_sheet,
    people_count,
    set_widths,
    write_heading,
    write_note,
    write_section,
    write_spanned,
)
from content.vlk_decision import is_wound

POSITION_RULE = "position"
NEW_ARRIVAL_RULE = "new_arrival"
VLK_RULE = "vlk"
SOMATIC_RULE = "somatic"
RULE_LABELS = {
    POSITION_RULE: "Не на посаді - 10 тис. не платимо",
    NEW_ARRIVAL_RULE: "Новоприбулий не на посаді - 10 тис. не платимо",
    VLK_RULE: f"Лікування понад {PAYMENT_LONG_TREATMENT_MONTHS} місяці без чинного строку у ВЛК - не платимо",
    SOMATIC_RULE: f"Лікування понад {PAYMENT_LONG_TREATMENT_MONTHS} місяці не через поранення - "
                  f"{to_display(PAYMENT_SOMATIC_TREATMENT_VALUE)}, а не 100 тис.",
}
# Що ОБЛІК для виплат пише замість виплати в дні правила (correct_payments);
# решта правил - лише попередження.
CORRECTED_VALUES = {VLK_RULE: PAYMENT_NOT_PAID_STATUS, SOMATIC_RULE: PAYMENT_SOMATIC_TREATMENT_VALUE}
_DATE_FORMAT = "%d.%m.%Y"


def _text(day):
    return day.strftime(_DATE_FORMAT)


def add_months(day, months):
    """Та сама дата через months календарних місяців (31.05 + 4 - 30.09)."""
    month_index = day.month - 1 + months
    year, month = day.year + month_index // 12, month_index % 12 + 1
    return date(year, month, min(day.day, calendar.monthrange(year, month)[1]))


def _by_person(items, find_name=lambda name: name):
    """{ПІБ: [записи книг]}; find_name - чиє це ПІБ у Табелі
    (roster_name_finder: книга буває з опискою)."""
    grouped = {}
    for item in items:
        grouped.setdefault(normalize_name(item["pib_raw"]), []).append(item)
    result = {}
    for name, found in grouped.items():
        result.setdefault(find_name(name), []).extend(found)
    return result


def _source(item):
    return f"{item['source_file']}: {item['source_sheet']}" if item.get("source_file") else item["source_sheet"]


# ------------------------------------------------------------ правило 1: посада


_POSITION_VALUES = frozenset(_normalize_for_compare(value) for value in PAYMENT_POSITION_REQUIRED_VALUES)
# Новоприбулі - статуси, яким 10 записується, коли підрозділ не уточнив
# (колонка "Якщо підрозділ не уточнив" аркуша «Статуси»: НОВ, Адап, БЗВП).
_NEW_ARRIVAL_STATUSES = frozenset(_normalize_for_compare(status) for status in PAYMENT_STATUS_FALLBACKS)


def _is_new_arrival(status):
    return status is not None and any(
        _normalize_for_compare(option) in _NEW_ARRIVAL_STATUSES for option in status_options(status))


def _covers(period, day):
    start, end = period["start_date"], period["end_date"]
    return (start is None or start <= day) and (end is None or day <= end)


def _position_details(period):
    """Чому людина не на посаді: причина з книги, дата наказу про призначення
    (лише Алф1 - з неї людина не на посаді) і звідки взято."""
    order_date = period["start_date"] if period["source_sheet"] == "Алф1" else None
    return {"reason": period["reason"], "order_date": order_date, "source_file": period.get("source_file"),
            "source_sheet": period["source_sheet"]}


# ------------------------------------------------------------ правила 2 і 3: лікування


_TREATMENT_STATUSES = frozenset(_normalize_for_compare(status) for status in PAYMENT_LONG_TREATMENT_STATUSES)
# Форми статусів лікування в ОБЛІК для виплат (ШП -> 10_МЕД, БПШП -> 100_БПШП):
# за ними видно лікування, навіть коли статус за значенням невідомий.
_TREATMENT_FORMS = frozenset(
    _normalize_for_compare(form) for status in PAYMENT_LONG_TREATMENT_STATUSES
    for form in _payment_converted_forms(status) if not isinstance(form, (int, float))
)


# 100 тис. за лікування після поранення і статуси записів книг, які самі
# кажуть про поранення (БПШП, ВПБП).
_WOUND_FORMS = _TREATMENT_FORMS - {_normalize_for_compare(PAYMENT_SOMATIC_TREATMENT_VALUE)}
_WOUND_STATUSES = frozenset(
    _normalize_for_compare(status) for status in PAYMENT_LONG_TREATMENT_STATUSES
    if _normalize_for_compare(PAYMENT_STATUS_CONVERSIONS.get(status)) in _WOUND_FORMS
)
# Небойове лікування за книгами: ШП, ЛМР чи "ШП/ЛМР/ВПСЗ" ЦВС. Сама лише ВПСЗ
# нічого не каже: у відпустці за станом здоров'я бувають і після поранення.
_NON_COMBAT_STATUSES = frozenset(map(_normalize_for_compare, status_options(ADDON_NON_COMBAT_TREATMENT_STATUS)))
# Найдовша перерва між пораненням і лікуванням, яке ще вважається його
# наслідком (днів): між виписками й відпустками людина ненадовго повертається.
_WOUND_GAP_DAYS = 30
_LEAVES = frozenset(map(_normalize_for_compare, LEAVE_STATUSES))


def _is_treatment_status(status):
    return any(_normalize_for_compare(option) in _TREATMENT_STATUSES for option in status_options(status))


def _is_treatment_day(actual, status):
    """Чи день Табеля - лікування: статус за значенням (status) з групи
    лікування, чи саме значення - форма такого статусу для виплат.

    Свідомо й тоді, коли за 10_МЕД стоїть не лікування (напр. РВЗ, а
    категорію 10_МЕД подав підрозділ у БЧС): підрозділ рахує людину на
    лікуванні. Хибної тривоги це не дає - понад 4 місяці набігає лише з
    записами лікування в книгах addons, що доходять до першої колонки."""
    if status is not None and _is_treatment_status(status):
        return True
    return isinstance(actual, str) and _normalize_for_compare(actual) in _TREATMENT_FORMS


def _is_paid(actual):
    """Виплата: число чи категорія на кшталт 10_МЕД / 100_БПШП, а не текстовий
    статус (ВПСЗ, ДТЛ, Розп ...)."""
    return _is_payment_category_value(actual)


def _treatment_intervals(records, last_date):
    """[(початок, кінець, запис)] записів лікування людини (records - усі її
    записи addons). Відкритий запис закінчується перед наступною подією людини
    (_period_end - та сама логіка, що й шкала звірки з addons): інакше давній
    рядок без дати виписки тягнув би лікування на роки."""
    return [
        (record["start_date"], _period_end(record, records, last_date), record)
        for record in records if _is_treatment_status(record["status"])
    ]


def _treatment_start(block_start, intervals, gap_days=1):
    """Початок лікування без перерви, що в Табелі почалось block_start (першим
    днем перевірених колонок): назад по записах addons, кожен з яких
    закінчується не раніше ніж за gap_days днів до вже знайденого початку.
    Повертає (початок, [записи ланцюжка])."""
    start, chain = block_start, []
    changed = True
    while changed:
        changed = False
        for first, last, record in intervals:
            if first < start and last >= start - timedelta(days=gap_days):
                start = first
                chain.append(record)
                changed = True
    return start, chain


def _merged_conclusions(conclusions):
    """Висновки ВЛК людини за датою, кожен - з "valid_until", останнім днем
    строку тривалого лікування (день висновку + строк; None - строку немає), і
    "sources". Висновок з тією самою датою в обох книгах - одна ВЛК, лише
    записана по-різному (реальний випадок: строк - у book61, а ЦВС каже тільки
    про відпустку): береться той, де є строк, а початок ВЛК - раніший."""
    by_date = {}
    for item in conclusions:
        by_date.setdefault(item["date"], []).append(item)
    merged = []
    for concluded, items in sorted(by_date.items()):
        fullest = max(items, key=lambda item: (item["treatment_days"] or 0, item["long_treatment"], len(item["text"])))
        wounds = {item["wound"] for item in items}
        days = fullest["treatment_days"]
        merged.append({
            **fullest, "start_date": min(item["start_date"] for item in items), "sources": items,
            "wound": True if True in wounds else False if False in wounds else None,
            "valid_until": concluded + timedelta(days=days) if days else None,
        })
    return merged


def _is_covered(conclusions, day):
    """Чи день покриває строк тривалого лікування за ВЛК: від початку самої
    ВЛК по "valid_until" включно."""
    return any(item["valid_until"] is not None and item["start_date"] <= day <= item["valid_until"]
               for item in conclusions)


def _vlk_details(conclusions, records, day):
    """ВЛК, з яких видно, чому день day не оплачується: остання (last_vlk) і
    та, чий строк закінчився найпізніше (ended_vlk), пізніша зі строком
    (later_vlk) і незавершена (open_vlk, запис addons)."""
    known = [item for item in conclusions if item["start_date"] <= day]
    last = known[-1] if known else None
    return {
        "last_vlk": last,
        "ended_vlk": max((item for item in known if item["valid_until"]), key=lambda item: item["valid_until"], default=None),
        "later_vlk": next((item for item in conclusions if item["start_date"] > day and item["valid_until"]), None),
        "open_vlk": next((record for record in records if record["status"] == VLK_STATUS and record["end_date"] is None
                          and record["start_date"] <= day and (last is None or record["start_date"] > last["date"])), None),
    }


def _not_wound_evidence(records, conclusions):
    """Записи книг і висновки ВЛК цього лікування, які кажуть, що воно не
    через поранення, - [] , якщо їх немає чи хоч щось каже про поранення."""
    statuses = [({_normalize_for_compare(option) for option in status_options(record["status"])}, record)
                for record in records]
    if any(options <= _WOUND_STATUSES for options, _record in statuses) or any(item["wound"] for item in conclusions):
        return []
    return ([record for options, record in statuses if options <= _NON_COMBAT_STATUSES and options - _LEAVES]
            + [item for item in conclusions if item["wound"] is False])


def _wounded_before(start, intervals, conclusions):
    """Чи книги знають про бойове поранення чи травму, наслідки яких
    лікуються з start: назад від нього по записах лікування з перервами, не
    довшими за _WOUND_GAP_DAYS. Поранення, після якого людина довше служила,
    до нового лікування не стосується."""
    since, chain = _treatment_start(start, intervals, _WOUND_GAP_DAYS)
    return (any({_normalize_for_compare(option) for option in status_options(record["status"])} <= _WOUND_STATUSES
                for record in chain)
            or any(item["wound"] and since <= item["date"] < start for item in conclusions))


def _treatment_rule(day, actual, start, chain, intervals, conclusions, records):
    """(правило, підстава) для дня виплати на лікуванні, що триває з start, чи
    (None, None) - виплата правильна. chain - записи addons, з яких видно
    початок; intervals, conclusions, records - усе про людину."""
    mark = add_months(start, PAYMENT_LONG_TREATMENT_MONTHS)
    if day <= mark:
        return None, None
    details = {"start": start, "mark": mark, "chain": sorted(chain, key=lambda record: record["start_date"])}
    if not _is_covered(conclusions, day):
        return VLK_RULE, {**details, **_vlk_details(conclusions, records, day)}
    if _normalize_for_compare(actual) in _WOUND_FORMS and not _wounded_before(start, intervals, conclusions):
        evidence = _not_wound_evidence([record for _first, last, record in intervals if last >= start],
                                       [item for item in conclusions if item["date"] >= start])
        if evidence:
            return SOMATIC_RULE, {**details, "evidence": evidence}
    return None, None


# ------------------------------------------------------------ пошук


def _add(found, key, rule, roster, details, day, actual):
    """День у запис key; новий запис - з підставою details цього, першого, дня."""
    found.setdefault(key, {**roster, "rule": rule, "details": details, "days": []})["days"].append((day, actual))


def find_payment_rule_violations(timesheet, period_records=(), no_position=(), vlk_conclusions=(), until=None):
    """Дні ОБЛІК для виплат timesheet (Timesheet зі statuses_behind_* - як
    після apply_payment_values), яких фінчастина не прийме (правила - у
    docstring модуля). period_records - записи книг addons (без ОБЛІК ППП),
    no_position - read_no_position_periods, vlk_conclusions -
    read_vlk_conclusions book61 і ЦВС; усі з "source_file". until - дата,
    обрана на старті (checked_date_columns).

    Записи лікування й ВЛК з опискою в ПІБ - людині Табеля
    (roster_name_finder; реальний випадок: у ЦВС ВЛК на 120 днів - на людину з
    опискою в по батькові). Посада - лише за точним ПІБ: наказ про нове
    призначення шукається теж за ним.

    Повертає [{"roster_pidrozdil", "roster_pib_raw", "rule", "details"
    (_position_details / _treatment_rule - на перший такий день), "days":
    [(дата, значення)]}] - по запису на людину, правило й підставу, у порядку
    Табеля. Посада перевіряється за тим значенням, яке лишиться після правила
    3 (100_ВПБП -> 10_МЕД)."""
    date_columns = checked_date_columns(timesheet, until)
    if not date_columns:
        return []
    last_date = date_columns[-1][1]
    pib_col = timesheet.label_columns[PIB_COLUMN_NAME]
    person_rows = timesheet.person_rows()
    find_name = roster_name_finder(person_rows)
    records_by_person = _by_person(period_records, find_name)
    no_position_by_person = _by_person(no_position)
    vlk_by_person = _by_person(vlk_conclusions, find_name)

    found = {}
    for normalized, row_idx in sorted(person_rows.items(), key=lambda item: item[1]):
        roster = {
            "roster_pidrozdil": _roster_pidrozdil(timesheet, row_idx),
            "roster_pib_raw": timesheet.ws.cell(row=row_idx, column=pib_col).value,
        }
        records = records_by_person.get(normalized, [])
        conclusions = _merged_conclusions(vlk_by_person.get(normalized, []))
        intervals = None
        block_start = None  # перший день лікування поспіль у Табелі
        for col_idx, day in date_columns:
            actual = timesheet.ws.cell(row=row_idx, column=col_idx).value
            status = _status_behind(timesheet, row_idx, day, actual)
            rule = None

            if actual is None or not _is_treatment_day(actual, status):
                block_start = None
            else:
                block_start = block_start or day
                if _is_paid(actual):
                    if intervals is None:
                        intervals = _treatment_intervals(records, last_date)
                    # Лікування, що почалося раніше за Табель, - назад по книгах.
                    start, chain = (_treatment_start(block_start, intervals) if block_start == date_columns[0][1]
                                    else (block_start, []))
                    rule, details = _treatment_rule(day, actual, start, chain, intervals, conclusions, records)
                    if rule is not None:
                        # Чому не платимо, буває різне: строк однієї ВЛК закінчився, а наступна його не дала.
                        last_vlk = details.get("last_vlk")
                        key = (normalized, rule, start, last_vlk and last_vlk["date"])
                        _add(found, key, rule, roster, details, day, actual)

            paid_as = CORRECTED_VALUES[SOMATIC_RULE] if rule == SOMATIC_RULE else actual
            if _normalize_for_compare(paid_as) in _POSITION_VALUES:
                period = next((item for item in no_position_by_person.get(normalized, ()) if _covers(item, day)), None)
                if period is not None:
                    rule = NEW_ARRIVAL_RULE if _is_new_arrival(status) else POSITION_RULE
                    key = (normalized, rule, period["source_sheet"], period["reason"], period["start_date"])
                    _add(found, key, rule, roster, _position_details(period), day, paid_as)
    return list(found.values())


def correct_payments(timesheet, violations, until=None):
    """Дні правил CORRECTED_VALUES - у клітинці ОБЛІК для виплат: замість
    виплати PAYMENT_NOT_PAID_STATUS (фінчастина її однаково зупиняє, а
    переписувати ОБЛІК вручну після кожної генерації - зайве; рішення
    користувача 23.12.2026) чи замість 100 тис. 10_МЕД (25.12.2026). Статус за
    колишньою виплатою лишається в Timesheet.statuses_behind_*: звірка з
    addons звіряє саме його (addon_mismatch_checker._status_behind). Решти
    правил це не стосується: там лише людина знає, що поставити замість
    виплати (Розп, РРез, Навч, НеВип), чи це ТВО. violations - уже без
    ігнорованих днів (drop_ignored). Повертає {правило: скільком людям}."""
    columns = {day: col_idx for col_idx, day in checked_date_columns(timesheet, until)}
    rows = timesheet.person_rows()
    people = {}
    for violation in violations:
        row_idx = rows.get(normalize_name(violation["roster_pib_raw"]))
        written = CORRECTED_VALUES.get(violation["rule"])
        if written is None or row_idx is None:
            continue
        for day, _value in violation["days"]:
            col_idx = columns.get(day)
            if col_idx is not None:
                cell = timesheet.ws.cell(row=row_idx, column=col_idx)
                cell.value = written
                _paint(cell, written)  # колір нового значення, а не колишньої виплати
                people.setdefault(violation["rule"], set()).add(row_idx)
    return {rule: len(found) for rule, found in people.items()}


def drop_ignored(violations, ignore_list):
    """Без днів людей з ignore_list ((ПІБ, початок, кінець) - таблиця
    "Ігнорування розбіжностей", звірка "Виплати - посада і ВЛК"); запис без
    жодного дня зникає."""
    periods = {}
    for name, start, end in ignore_list:
        periods.setdefault(normalize_name(name), []).append((start, end))
    kept = []
    for violation in violations:
        ignored = periods.get(normalize_name(violation["roster_pib_raw"]), ())
        days = [(day, value) for day, value in violation["days"]
                if not any(start <= day <= end for start, end in ignored)]
        if days:
            kept.append({**violation, "days": days})
    return kept


# ------------------------------------------------------------ звіт
#
# Аркуш для звичайного користувача (прохання 22.12.2026: колонку "Підстава"
# одним рядком з крапками з комою не зрозуміти): угорі - підсумок і що робити,
# далі розділ на кожне правило з поясненням простими словами; дати - окремими
# колонками, а звідки програма це взяла, - сірим у кінці рядка.


def _values_text(days, written=None):
    """Значення клітинок днів; written - що програма записала замість них
    (correct_payments): "10_МЕД →" і з нового рядка "НеВип" (в один рядок
    клітинка вміщує не кожну пару, і нове значення ховалось би)."""
    values = ", ".join(dict.fromkeys(str(_display_value(value)) for _day, value in days))
    return f"{values} →\n{to_display(written)}" if written else values


def _sources_text(items):
    """"book61 (ШП, ВП), ЦВС (СОМАТИКА-ПОРАНЕНІ)" - аркуші, згруповані за
    книгою, у порядку появи."""
    by_file = {}
    for item in items:
        sheets = by_file.setdefault(item.get("source_file") or "", [])
        if item["source_sheet"] not in sheets:
            sheets.append(item["source_sheet"])
    return ", ".join(f"{book} ({', '.join(sheets)})" if book else ", ".join(sheets) for book, sheets in by_file.items())


def position_texts(violation):
    """Тексти рядка розділу "Не на посаді": чому і звідки взято."""
    details = violation["details"]
    why = details["reason"][:1].upper() + details["reason"][1:]
    if details["order_date"] is not None:
        why += f"; наказ про призначення на посаду від {_text(details['order_date'])}"
    source = f"{details['source_file']}, аркуш «{details['source_sheet']}»" if details.get("source_file") \
        else f"аркуш «{details['source_sheet']}»"
    return {"why": why, "source": source}


def _days_text(count):
    """"1 день", "4 дні", "60 днів"."""
    if count % 10 == 1 and count % 100 != 11:
        return f"{count} день"
    return f"{count} дні" if count % 10 in (2, 3, 4) and count % 100 not in (12, 13, 14) else f"{count} днів"


def _treatment_source(details):
    return f"Лікування: {_sources_text(details['chain'])}, ОБЛІК" if details["chain"] else "Лікування: ОБЛІК"


def vlk_texts(violation):
    """Тексти рядка розділу про ВЛК: дати, що написано у ВЛК, чому за ці дні не
    платимо і звідки взято."""
    details = violation["details"]
    last, ended, later, opened = (details[key] for key in ("last_vlk", "ended_vlk", "later_vlk", "open_vlk"))
    if last is None:
        why = "ВЛК у книгах немає"
    elif ended is not None:
        why = (f"Строк за ВЛК закінчився {_text(ended['valid_until'])} "
               f"({_days_text(ended['treatment_days'])} від {_text(ended['date'])})")
        if last is not ended:
            why += f", а ВЛК {_text(last['date'])} нового строку не дала"
    elif last["long_treatment"]:
        why = "У ВЛК не вказано, скільки днів триватиме лікування"
    else:
        why = "У ВЛК не написано «потребує тривалого лікування»"
    if later is not None:
        why += f"\nНаступна ВЛК діє з {_text(later['start_date'])}"
    if opened is not None:
        why += f"\nНова ВЛК триває з {_text(opened['start_date'])}, висновку ще немає"

    shown = sorted({item["date"]: item for item in (ended, last) if item is not None}.items())
    written = [item["text"] or "рішення не записано" for _date, item in shown]
    if len(shown) > 1:
        written = [f"{_text(day)}: {text}" for (day, _item), text in zip(shown, written)]
    vlks = [source for item in (ended, last, later) if item is not None for source in item["sources"]]
    source = _treatment_source(details) + (f"\nВЛК: {_sources_text(vlks)}" if vlks else "")
    return {
        "start": _text(details["start"]), "mark": _text(details["mark"]),
        "last": _text(last["date"]) if last else "немає", "written": "\n".join(written) or "-", "why": why,
        "source": source,
    }


def somatic_texts(violation):
    """Тексти рядка розділу "не через поранення": з якого дня лікується, що про
    це кажуть книги (статуси записів лікування і остання така ВЛК) і звідки
    взято."""
    evidence = violation["details"]["evidence"]
    statuses = dict.fromkeys(item["status"] for item in evidence if "status" in item)
    vlks = [item for item in evidence if "status" not in item]
    why = [f"У книгах лікування записано як {', '.join(statuses)}, а не після поранення"] if statuses else []
    if vlks:
        # Причину пишуть у самому рішенні ("у зв'язку з хворобою") чи поруч ("не по пораненню").
        said = f"«{vlks[-1]['text']}»" if is_wound(vlks[-1]["text"]) is False else "не по пораненню"
        why.append(f"ВЛК {_text(vlks[-1]['date'])}: {said}")
    return {"start": _text(violation["details"]["start"]), "why": "\n".join(why), "source": _sources_text(evidence)}


# Колонки аркуша: спільні - №, підрозділ, ПІБ, дні, скільки днів, значення;
# далі в кожного розділу свої (у розділі "Не на посаді" - об'єднані).
_PIB_COL, _IGNORE_COL = 3, 4  # колонки аркуша
_WIDTHS = [5, 12, None, ignore_marks.WIDTH, 15, 7, 16, 13, 13, 13, 34, 30, 34]
_COMMON_COLUMNS = [("№", 1), ("Підрозділ", 1), ("ПІБ", 1), (ignore_marks.HEADER, 1), ("Дні", 1), ("Днів", 1),
                   ("Значення в ОБЛІК", 1)]
_POSITION_COLUMNS = _COMMON_COLUMNS + [("Чому не на посаді", 4), ("Звідки взято", 2)]
_VLK_COLUMNS = _COMMON_COLUMNS + [("Лікується з", 1), (f"{PAYMENT_LONG_TREATMENT_MONTHS} місяці минуло", 1),
                                  ("Остання ВЛК", 1), ("Що написано у ВЛК", 1), ("Чому не платимо", 1),
                                  ("Звідки взято", 1)]
_SOMATIC_COLUMNS = _COMMON_COLUMNS + [("Лікується з", 1), ("Чому не 100 тис.", 4), ("Звідки взято", 1)]
_POSITION_VALUES_TEXT = ", ".join(str(value) for value in PAYMENT_POSITION_REQUIRED_VALUES)
# Підказки розділів (прохання користувача 22.12.2026: "не розумію, як
# виправляти"): правило наказу 260 одним реченням, далі - що саме поставити в
# ОБЛІК у кожному випадку. Статус замість виплати - той, що вже є й рапорт його
# не оплачує: Розп (п.2 розд. XXXIV - 10 тис. не платять у розпорядженні чи
# звільненим від посад), ШП (лікування без ВЛК після 4 місяців - п.9 розд. I).
# ТВО тут - людина без посади, яку наказом допустили тимчасово виконувати
# обов'язки за посадою (виняток п.2), а не той, хто заміщає відсутнього
# штатного командира: той має свою посаду, і book61 його не показує без посади.
_POSITION_HINT = (
    "За book61 людина в ці дні не на посаді: на аркуші «Алф1» - «Не прийняв посаду» чи посада порожня, на «Алф2» - "
    f"виведена в розпорядження. Такій людині 10 тис. ({_POSITION_VALUES_TEXT}) не платять (п.2 розд. XXXIV наказу "
    f"260). Як виправити: 1) людина справді без посади - поставте в ці дні {ROZP_STATUS} замість "
    f"{_POSITION_VALUES_TEXT}; 2) людину вже призначено - внесіть наказ про призначення в book61 («Алф1», «Дата "
    "наказу призначення на посаду»); 3) у ці дні вона за наказом тимчасово виконує обов'язки за посадою (ТВО) - "
    "10 тис. їй платять: оберіть у її рядку «Ігнорувати». Це не ТВО, що заміщає відсутнього штатного командира: "
    "такий має свою посаду, і сюди він не потрапляє."
)
# Новоприбулі (рішення користувача 22.12.2026): частина бойова, тож 10 тис. -
# лише тому, хто вже на посаді (не ТВО) і проходить підготовку в нас; інакше -
# РРез чи Навч, яких рапорт не оплачує. Варіанта "ТВО - в ігнорування" тут немає.
_NEW_ARRIVAL_STATUSES_TEXT = ", ".join(str(status) for status in PAYMENT_STATUS_FALLBACKS)
_NEW_ARRIVAL_HINT = (
    f"Новоприбулий ({_NEW_ARRIVAL_STATUSES_TEXT}) отримує 10 тис., лише коли вже призначений на посаду (не ТВО) і "
    "проходить підготовку в нашій частині. За book61 у ці дні він не на посаді (п.2 розд. XXXIV наказу 260: 10 тис. "
    "не платять змінному складу резерву й тим, хто на навчанні в навчальних частинах). Як виправити: 1) людина в роті "
    "резерву - поставте в ці дні РРез замість 10; 2) людина на навчанні - поставте Навч; 3) людину вже призначено - "
    "внесіть наказ про призначення в book61 («Алф1», «Дата наказу призначення на посаду»)."
)
_VLK_HINT = (
    f"Після {PAYMENT_LONG_TREATMENT_MONTHS} місяців безперервного лікування гроші платять лише на підставі висновку "
    "ВЛК і рішення командира (п.9 розд. I наказу 260): у ВЛК має бути написано «потребує тривалого лікування протягом "
    "... днів», і від дня висновку ці дні ще не минули. Тут - ті, у кого такої ВЛК немає чи її строк закінчився, тож "
    f"замість виплати ОБЛІК для виплат уже пише {to_display(PAYMENT_NOT_PAID_STATUS)} (не виплачувати). Як виправити: "
    "нова ВЛК є - внесіть її в ЦВС («Рішення влк») чи book61 («результат ВЛК») словами з довідки, і наступного разу "
    "виплата лишиться; виплата все ж правильна - оберіть у її рядку «Ігнорувати», і програма платитиме ці дні."
)
_SOMATIC_HINT = (
    "100 тис. за лікування платять лише після поранення (п.11 розд. XXXIV наказу 260), а за книгами ці люди лікуються "
    f"не через поранення, і бойового поранення незадовго до цього лікування теж немає. Тож замість 100 тис. ОБЛІК для виплат уже пише {to_display(PAYMENT_SOMATIC_TREATMENT_VALUE)}. "
    "Як виправити: поранення було - виправте запис у ЦВС чи book61, і наступного разу 100 тис. лишаться; виплата все ж "
    "правильна - оберіть у її рядку «Ігнорувати», і програма платитиме ці дні."
)


def _common_values(number, violation, written=None):
    days = [day for day, _value in violation["days"]]
    return [number, violation["roster_pidrozdil"], violation["roster_pib_raw"], None, day_ranges(days), len(days),
            _values_text(violation["days"], written)]


def _of_rule(violations, rule):
    return [violation for violation in violations if violation["rule"] == rule]


def violation_people(violations):
    """Скільки різних людей серед записів (людина може мати обидва правила
    чи два лікування)."""
    return len({normalize_name(violation["roster_pib_raw"]) for violation in violations})


def _subtitle(violations):
    parts = [f"{label} - {people_count(violation_people(group))}"
             for rule, label in ((POSITION_RULE, "без посади"), (NEW_ARRIVAL_RULE, "новоприбулі без посади"),
                                 (VLK_RULE, "без чинного строку у ВЛК"), (SOMATIC_RULE, "100 тис. не через поранення"))
             if (group := _of_rule(violations, rule))]
    return f"ОБЛІК для виплат · {people_count(violation_people(violations))}: " + ", ".join(parts)


def _position_section(violations, hint=_POSITION_HINT):
    rows = [_common_values(number, violation) + [texts["why"], texts["source"]]
            for number, violation in enumerate(violations, start=1) for texts in (position_texts(violation),)]
    # Колонка 6 - значення в ОБЛІК (блакитне), 7 - чому не на посаді.
    return hint, _POSITION_COLUMNS, rows, {6: WARNING_FILL, 7: MISMATCH_FILL}, {0, 3, 4, 5, 6}, {8}


def _new_arrival_section(violations):
    return _position_section(violations, _NEW_ARRIVAL_HINT)


def _vlk_section(violations):
    rows = [_common_values(number, violation, CORRECTED_VALUES[VLK_RULE])
            + [texts[key] for key in ("start", "mark", "last", "written", "why", "source")]
            for number, violation in enumerate(violations, start=1) for texts in (vlk_texts(violation),)]
    # Колонка 11 - чому не платимо.
    return _VLK_HINT, _VLK_COLUMNS, rows, {6: WARNING_FILL, 11: MISMATCH_FILL}, {0, 3, 4, 5, 6, 7, 8, 9}, {12}


def _somatic_section(violations):
    rows = [_common_values(number, violation, CORRECTED_VALUES[SOMATIC_RULE])
            + [texts[key] for key in ("start", "why", "source")]
            for number, violation in enumerate(violations, start=1) for texts in (somatic_texts(violation),)]
    return _SOMATIC_HINT, _SOMATIC_COLUMNS, rows, {6: WARNING_FILL, 8: MISMATCH_FILL}, {0, 3, 4, 5, 6, 7}, {9}


_SECTIONS = ((POSITION_RULE, _position_section), (NEW_ARRIVAL_RULE, _new_arrival_section), (VLK_RULE, _vlk_section),
             (SOMATIC_RULE, _somatic_section))


def write_payment_rules_report(violations, path):
    """Аркуш PAYMENT_RULES_SHEET_TITLE у path (mis_match.xlsx; інші аркуші
    лишаються): розділ на кожне правило, рядок на кожен запис
    find_payment_rule_violations. Без записів - свій старий аркуш
    прибирається, повертає None; інакше - path."""
    owns = owns_title(PAYMENT_RULES_SHEET_TITLE)
    if not violations:
        return drop_own_sheets(path, owns)
    widths = list(_WIDTHS)
    widths[_PIB_COL - 1] = pib_column_width(violation["roster_pib_raw"] for violation in violations)

    wb = open_report_book(path, owns)
    ws = wb.create_sheet(PAYMENT_RULES_SHEET_TITLE)
    row = write_heading(ws, "Виплати, які фінчастина не прийме", _subtitle(violations))
    row = write_note(ws, row, [
        ("Що тут.", "Виплати з ОБЛІК для виплат, яких фінчастина не прийме, - перевірено за книгами "
                    "resources/addons. ОБЛІК програма сама змінила лише в днях лікування понад "
                    f"{PAYMENT_LONG_TREATMENT_MONTHS} місяці: там уже {to_display(PAYMENT_NOT_PAID_STATUS)} (не "
                    f"виплачувати) чи {to_display(PAYMENT_SOMATIC_TREATMENT_VALUE)} - значення після стрілки."),
        ("Що робити.", "У кожному розділі нижче сказано, що робити. Де треба поставити інший статус замість "
                       "виплати, міняйте ОБЛІК.xlsx, з якого робите рапорт: тоді рапорт ці дні не оплатить. Якщо ж "
                       "бракує запису в книгах addons (наказ про посаду, ВЛК), внесіть його туди, і попередження "
                       "зникне. Якщо виплата правильна - оберіть у рядку людини «Ігнорувати», збережіть і закрийте "
                       "файл: програма впише виняток у НАЛАШТУВАННЯ.xlsx («Ігнорування розбіжностей», звірка "
                       f"«{PAYMENT_RULES_SHEET_TITLE}»), і ці дні надалі лишаться без змін і без попередження."),
    ], widths)
    sections = [(RULE_LABELS[rule], group, build(group))
                for rule, build in _SECTIONS if (group := _of_rule(violations, rule))]
    for number, (label, group, (hint, columns, rows, fills, centered, muted)) in enumerate(sections, start=1):
        row = write_section(ws, row, f"{number}. {label} ({people_count(violation_people(group))})", hint, widths)
        header_row = row
        row = write_spanned(ws, row, columns, rows, widths, fill=lambda col, _value, fills=fills: fills.get(col),
                            muted=muted, centered=centered, bold={2})
        for offset, violation in enumerate(group, start=1):
            ignore_marks.add_choice(ws, header_row + offset, _IGNORE_COL, name=violation["roster_pib_raw"],
                                    check=PAYMENT_RULES_IGNORE_KEY, days=[day for day, _value in violation["days"]])
    set_widths(ws, widths)
    finish_sheet(ws)
    return save_report_book(wb, path)
