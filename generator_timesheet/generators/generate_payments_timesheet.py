from collections import Counter
from typing import NamedTuple

import constants
from constants import (
    ADDONS_DIR,
    CALCULATION_PEOPLE,
    CALCULATION_SUM,
    INFORMATION_UNIT_DIR,
    MINIMUM_ON_30_EXCLUDED_NAMES,
    PAYMENT_LONG_TREATMENT_MONTHS,
    PAYMENT_MISMATCH_REPORT_FILE_NAME,
    PAYMENT_NOT_PAID_STATUS,
    PAYMENT_SOMATIC_TREATMENT_VALUE,
    PAYMENTS_OUTPUT_FILE_NAME,
    PERSONEL_LIST_FILE_NAME,
    PERSONEL_LIST_SHEET_NAME,
    REPORT_DIR,
    SUBDIVISION_MINIMUM_ON_30,
)
from content.calculation_sheet import add_calculation_sheet, enable_checkboxes
from content.information_unit_reader import read_information_unit_snapshot, snapshot_values
from content.oblik_timesheet import (
    Timesheet,
    apply_payment_values,
    fill_task_column,
    highlight_people_on_30,
    mark_not_paid,
    minimum_on_30_counts,
    minimum_on_30_shortfalls,
    on_30_period,
    people_on_30,
    normalize_name,
)
from content.mismatch_workbook import (
    PAYMENT_RULES_SHEET_TITLE,
    PAYMENT_SHEET_TITLE,
    PAYMENTS_REVIEW_SHEET_TITLE,
    REVIEW_SHEET_TITLE,
)
from content.payment_eligibility import (
    SOMATIC_RULE,
    VLK_RULE,
    correct_payments,
    drop_ignored,
    find_payment_rule_violations,
    violation_people,
    write_payment_rules_report,
)
from content.unit_check_sheet import people_count
from content.status_names import to_display
from content.payment_mismatch_checker import drop_ignored_records, find_mismatches, write_mismatch_report
from generators.check_addon_mismatches import _read_addons, addon_files
from generators.generate_timesheet import _build_timesheet, _finish
from utils import run_report
from utils.logging_utils import print_blue, print_cyan, print_green, print_yellow


# Скільки дат показувати в одному повідомленні _wrong_month_message: файл, де
# ТАБЕЛЬ цілком за інший місяць, інакше дав би рядок на 31 дату.
_WRONG_MONTH_DATES_SHOWN = 5


def _main_month(period_dates):
    """(рік, місяць) ОБЛІК - найчастіший серед його колонок-дат. Базова колонка
    (31.10 в ОБЛІК за листопад) - з попереднього місяця, тож просто перший чи
    будь-який день не підходить."""
    (year, month), _count = Counter((day.year, day.month) for day in period_dates).most_common(1)[0]
    return year, month


def _wrong_month_dates_by_file(snapshot, period_dates):
    """{(назва файлу information_unit, аркуш): [дати за зростанням]} - дати,
    місяць чи рік яких не збігається з ОБЛІК (_main_month), і яких немає серед
    колонок ОБЛІК. Значення за такі дати apply_payment_values мовчки не бере -
    для них немає колонки. Реальний випадок (файл підрозділу, 24.11.2026): у заголовку
    ТАБЕЛЬ між 16.11 і 18.11 стояло 17.10.2026, формат "дд.мм.рр" показував
    "17.10.26", і на 17.11 у людей підрозділу лишався РВЗ з "Немає категорії
    виплати". Базова колонка 31.10 (вона є і в ОБЛІК) сюди не потрапляє.
    Дата не виправляється автоматично (рішення користувача): її має виправити
    підрозділ у своєму файлі. Аркуш - SnapshotEntry.sheet (None - дата з назви
    файлу чи заголовка аркуша БЧС)."""
    main_month = _main_month(period_dates)
    wrong = {}
    for (_person, day), entries in snapshot.items():
        if day in period_dates or (day.year, day.month) == main_month:
            continue
        for entry in entries:
            wrong.setdefault((entry.file_name, entry.sheet), set()).add(day)
    return {
        source: sorted(days)
        for source, days in sorted(wrong.items(), key=lambda item: (item[0][0], item[0][1] or ""))
    }


def _wrong_month_message(file_name, sheet, days, main_month):
    """Текст червоного повідомлення про один файл з _wrong_month_dates_by_file -
    такий, щоб його можна було скопіювати й надіслати підрозділу (рішення
    користувача): файл, аркуш, хибні дати й поточний місяць ОБЛІК. Що саме
    неправильне - місяць, рік чи обидва - видно з усіх дат файлу. Лише ASCII й
    кирилиця (див. utils/logging_utils.py)."""
    shown = ", ".join(day.strftime("%d.%m.%Y") for day in days[:_WRONG_MONTH_DATES_SHOWN])
    if len(days) > _WRONG_MONTH_DATES_SHOWN:
        shown += f" та ще {len(days) - _WRONG_MONTH_DATES_SHOWN}"
    year, month = main_month
    month_wrong = any(day.month != month for day in days)
    year_wrong = any(day.year != year for day in days)
    if month_wrong and year_wrong:
        what, now = "неправильні місяць і рік", f"зараз {month} місяць {year} року"
    elif year_wrong:
        what, now = "неправильний рік", f"зараз {year} рік"
    else:
        what, now = "неправильний місяць", f"зараз {month} місяць"
    where = f" в аркуші \"{sheet}\"" if sheet else ""
    return f"У файлі \"{file_name}\"{where} {what}: {shown}, {now}. Поправте, будь ласка."


def _warn_about_wrong_month(snapshot, timesheet):
    """Повідомлення (блакитним: помилка в чужому файлі) на кожен файл information_unit з датами не з
    місяця ОБЛІК (_wrong_month_dates_by_file)."""
    period_dates = {day for _col, day in timesheet.date_columns}
    main_month = _main_month(period_dates)
    for (file_name, sheet), days in _wrong_month_dates_by_file(snapshot, period_dates).items():
        message = _wrong_month_message(file_name, sheet, days, main_month)
        print_cyan(message)
        run_report.add(run_report.THEIRS, message, order=3)


def _warn_about_unknown_ticked(names):
    """ПІБ з таблиці "Кого позначати", яких в ОБЛІК немає: без повідомлення
    людина мовчки не потрапила б у розрахунок."""
    if names:
        text = (f"Аркуш «Розрахунок»: у списку «Кого позначати» є ПІБ, яких немає в ОБЛІК: {', '.join(names)} - "
                "виправте в НАЛАШТУВАННЯ.xlsx.")
        print_yellow(text)
        run_report.add(run_report.YOURS, text, order=3)


def _drop_unresolved_already_in_mismatch_report(unresolved, records):
    """Прибирає з unresolved записи apply_payment_values ("підрозділ подає
    [...] - не єдине числове значення категорії виплати") для тих людини й
    дати, що вже показані як розбіжність в "Розбіжності БЧС" (mis_match.xlsx)
    (find_mismatches завжди порівнює DEFAULT_STATUS, тож ця розбіжність там
    уже є). Інакше той самий факт був би у двох файлах; лишається докладніший
    звіт - він показує конкретний файл-джерело. Записи без відповідника в
    records (напр. "Немає категорії виплати" - підрозділ нічого не подав)
    лишаються: "Розбіжності БЧС" (mis_match.xlsx) про них нічого не каже."""
    flagged = {
        (normalize_name(record["roster_pib_raw"]), date_value)
        for record in records
        for date_value in record["dates"]
    }
    return [
        item for item in unresolved
        if (normalize_name(item.get("pib_raw") or ""), item.get("report_date")) not in flagged
    ]


def _payment_rule_violations(timesheet, addons_dir, until):
    """Виплати, яких фінчастина не прийме (content/payment_eligibility.py), за
    книгами addons_dir (без ОБЛІК ППП - для цих правил він не потрібен, а
    читається найдовше). Книг немає - перевірки немає ([]): про це вже каже
    підказка index.py після генерації."""
    paths = addon_files(addons_dir)
    if not paths:
        return []
    addons = _read_addons(paths, include_ppp=False)
    if "book61" not in addons.files_by_kind:
        text = f"У {addons_dir} немає book61 - чи людина на посаді, не перевірено."
        print_blue(text)
        run_report.add(run_report.YOURS, text, order=5)
    violations = find_payment_rule_violations(timesheet, addons.period_records, addons.no_position,
                                              addons.vlk_conclusions, until)
    return drop_ignored(violations, constants.PAYMENT_RULES_IGNORE_LIST)


def generate_payments_timesheet(
    report_dir=REPORT_DIR,
    personel_list_file_name=PERSONEL_LIST_FILE_NAME,
    personel_list_sheet_name=PERSONEL_LIST_SHEET_NAME,
    information_unit_dir=INFORMATION_UNIT_DIR,
    output_file_name=PAYMENTS_OUTPUT_FILE_NAME,
    mismatch_report_file_name=PAYMENT_MISMATCH_REPORT_FILE_NAME,
    minimum_on_30_excluded=MINIMUM_ON_30_EXCLUDED_NAMES,
    until=None,
    addons_dir=None,
    check_payment_rules=True,
):
    """Той самий табель, що й generate_timesheet, але другим проходом у кожну
    клітинку зі статусом DEFAULT_STATUS ("РВЗ") підставляється категорія
    виплати (число, напр. 100/30), яку подає підрозділ людини у
    resources/information_unit/*.xlsx (аркуші ТАБЕЛЬ і БЧС, content/
    information_unit_reader.py). output_file_name - той самий "ОБЛІК.xlsx",
    що й у generate_timesheet: прогони завжди окремі, а output/ очищається
    перед кожним.

    Ще до збереження результат звіряється з кожним файлом information_unit
    окремо (find_mismatches). Розбіжності - аркуш "Розбіжності БЧС" файлу
    mismatch_report_file_name (mis_match.xlsx) з текстом командирам унизу;
    люди й дати з "Ігнорування розбіжностей" (звірка BCHS) туди не потрапляють
    (drop_ignored_records). Зауваження ручної перевірки - аркуш "Ручна
    перевірка виплат" того самого файлу: без тих, що вже є в "Розбіжності БЧС"
    чи на аркуші "Ручна перевірка". Клітинки ПІБ людей на 30
    з 1-го числа до until (дата, обрана на старті; None - увесь місяць),
    крім minimum_on_30_excluded, заливаються кольором статусу 30
    (highlight_people_on_30). Одразу після ПІБ - колонка "Завдання яке виконує військовослужбовець" з
    аркушів БЧС (fill_task_column).

    Виплати, яких фінчастина не прийме (10 тис. без посади, лікування понад 4
    місяці без чинного строку у ВЛК чи 100 тис. не через поранення -
    content/payment_eligibility.py), за книгами addons_dir (None - ADDONS_DIR)
    з 1-ї колонки-дати по until (дата, обрана на старті) - аркуш "Виплати -
    посада і ВЛК" того самого mis_match.xlsx. Дні лікування ОБЛІК для виплат
    одразу виправляє (correct_payments): PAYMENT_NOT_PAID_STATUS ("НеВип", не
    виплачувати) чи 10_МЕД замість 100 тис.; без посади - лише попередження.
    check_payment_rules False (знята галочка в index.py) - цієї перевірки немає:
    ні аркуша, ні виправлень.

    Повертає (output_path, unresolved, mismatch_report_path). Третій елемент -
    шлях до mis_match.xlsx, якщо є хоч одна розбіжність з БЧС чи виплата, якої
    фінчастина не прийме, інакше None: так index.py знає, чи пропонувати
    відкрити звіт.

    Рапорти, пізніші за until, не читаються (_build_timesheet): табель
    заповнено по обрану дату.

    НеВип, вписаний в ОБЛІК (mark_not_paid), стає замість виплати."""
    timesheet, unresolved = _build_timesheet(report_dir, personel_list_file_name, personel_list_sheet_name, until)

    # Файли information_unit читаються один раз: той самий знімок дає і
    # категорії виплати, і звірку з кожним файлом окремо, а заодно - завдання
    # людей з аркушів БЧС.
    tasks = {}
    snapshot, skipped_files = read_information_unit_snapshot(information_unit_dir, tasks)
    # Ще до збереження: повідомлення має з'явитися, навіть якщо ОБЛІК.xlsx
    # відкритий в Excel і _finish нижче впаде з PermissionError.
    _warn_about_wrong_month(snapshot, timesheet)
    payment_unresolved = apply_payment_values(timesheet, snapshot_values(snapshot))
    records = find_mismatches(timesheet, snapshot)
    # Після звірки з БЧС (підрозділ подає виплату, і це не розбіжність) і до
    # перевірки виплат: там, де вже НеВип, питати нічого.
    mark_not_paid(timesheet)
    payment_unresolved = _drop_unresolved_already_in_mismatch_report(payment_unresolved, records)
    # Правило мінімуму людей на 30 сюди не входить: index.py одразу після
    # генерації друкує його в терміналі (check_minimum_on_30_file).

    unresolved = unresolved + skipped_files + payment_unresolved
    # До fill_task_column: нова колонка зсуває колонки-дати.
    violations = (_payment_rule_violations(timesheet, ADDONS_DIR if addons_dir is None else addons_dir, until)
                  if check_payment_rules else [])
    corrected = correct_payments(timesheet, violations, until)

    highlight_people_on_30(timesheet, minimum_on_30_excluded, until)
    # Останнім перед збереженням: нова колонка зсуває колонки-дати.
    fill_task_column(timesheet, tasks)
    # Після нової колонки: формули знають, де дати.
    _warn_about_unknown_ticked(add_calculation_sheet(timesheet, CALCULATION_SUM, CALCULATION_PEOPLE))
    output_path, unresolved = _finish(
        timesheet, unresolved, output_file_name, mismatch_report_file_name,
        exclude_pairs=constants.PAYMENTS_REVIEW_EXCLUDE_PAIRS, review_title=PAYMENTS_REVIEW_SHEET_TITLE,
        listed_on=REVIEW_SHEET_TITLE,
    )
    enable_checkboxes(output_path)

    # Лише звіти: значення ОБЛІК уже записано.
    records = drop_ignored_records(records, constants.BCHS_IGNORE_LIST)
    mismatch_report_path = write_mismatch_report(records, mismatch_report_file_name)
    if records:
        print_yellow(f"Розбіжностей ОБЛІК з файлами БЧС: {len(records)}",
                     f"{mismatch_report_file_name}, аркуш «{PAYMENT_SHEET_TITLE}»")
    else:
        print_green("Розбіжностей ОБЛІК з файлами БЧС немає.")

    rules_report_path = write_payment_rules_report(violations, mismatch_report_file_name)
    if violations:
        print_yellow(f"Виплата, якої фінчастина не прийме (посада, ВЛК): {people_count(violation_people(violations))}",
                     f"{mismatch_report_file_name}, аркуш «{PAYMENT_RULES_SHEET_TITLE}»")
    long_treatment = f"лікування понад {PAYMENT_LONG_TREATMENT_MONTHS} місяці"
    if VLK_RULE in corrected:
        text = (f"Замість виплати записано {to_display(PAYMENT_NOT_PAID_STATUS)} (не виплачувати) - "
                f"{people_count(corrected[VLK_RULE])}: {long_treatment}, а строку тривалого лікування у ВЛК немає чи "
                "він закінчився.")
        print_yellow(text)
        run_report.add(run_report.DONE, text, order=3)
    if SOMATIC_RULE in corrected:
        text = (f"Замість 100 тис. записано {to_display(PAYMENT_SOMATIC_TREATMENT_VALUE)} - "
                f"{people_count(corrected[SOMATIC_RULE])}: {long_treatment} не через поранення.")
        print_yellow(text)
        run_report.add(run_report.DONE, text, order=3)

    return output_path, unresolved, mismatch_report_path or rules_report_path


class MinimumOn30Check(NamedTuple):
    people_count: int  # людей на 30 за період (без тих, кого правило не стосується)
    shortfalls: list  # minimum_on_30_shortfalls: [{"subdivision", "count", "minimum"}]
    has_minimums: bool  # чи заданий "Мінімум на 30" хоч для одного підрозділу
    first_day: object = None  # перший і останній день періоду (on_30_period); None - днів немає
    last_day: object = None
    planned: int = 0  # сума "Мінімум на 30" усіх підрозділів
    subdivisions: tuple = ()  # minimum_on_30_counts: усі підрозділи, не лише з нестачею


def check_minimum_on_30_file(file_path, minimums=SUBDIVISION_MINIMUM_ON_30, excluded=MINIMUM_ON_30_EXCLUDED_NAMES,
                             until=None):
    """Правило "мінімум людей підрозділу на 30" (рішення користувача; замість
    колишнього "категорія 100 поспіль" і Перевірка_категорії_100.xlsx) для
    готового файлу ОБЛІК для виплат - обраного користувачем чи щойно
    згенерованого, без перебудови табеля й без запису: скільки людей на 30 з
    1-го числа місяця до until (дата, обрана на старті; None - увесь місяць;
    people_on_30) і в яких підрозділах їх менше за "Мінімум на 30" (таблиця
    "Підрозділи"). Файлу не пише - результат друкує index.py."""
    timesheet = Timesheet(file_path, PERSONEL_LIST_SHEET_NAME)
    period = on_30_period(timesheet, until)
    return MinimumOn30Check(len(people_on_30(timesheet, excluded, until)),
                            minimum_on_30_shortfalls(timesheet, minimums, excluded, until), bool(minimums),
                            period[0][0] if period else None, period[-1][0] if period else None,
                            sum(minimums.values()), minimum_on_30_counts(timesheet, minimums, excluded, until))


if __name__ == "__main__":  # pragma: no cover
    print(check_minimum_on_30_file(generate_payments_timesheet()[0]))
