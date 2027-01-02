import glob
import os
import zipfile
from collections import Counter
from typing import NamedTuple, Optional

from openpyxl.utils.exceptions import InvalidFileException

import constants
from constants import (
    ADDON_BOOK_KINDS,
    ADDON_IGNORE_LIST_KEYS,
    ADDON_MISMATCH_REPORT_FILE_NAME,
    ADDON_PPP_KIND,
    ADDON_TREATMENT_JOURNAL_KIND,
    ADDONS_CROSS_CHECK_REPORT_FILE_NAME,
    ADDONS_DIR,
    INFORMATION_UNIT_DIR,
    PERSONEL_LIST_FILE_NAME,
    PERSONEL_LIST_SHEET_NAME,
)
from content import addon_reader, cvs_reader, ppp_reader, training_journal_reader, treatment_journal_reader
from content.addon_cross_checker import find_addon_conflicts, write_addon_conflicts_report
from content.addon_mismatch_checker import (
    _mismatch_days,
    checked_date_columns,
    drop_ignored_dates,
    find_period_mismatches,
    find_position_mismatches,
    find_rank_mismatches,
    unmapped_people_in_roster,
    write_addon_mismatch_report,
)
from content.excel_compat import saved_on
from content.information_unit_reader import read_payment_values
from content.oblik_timesheet import Timesheet, apply_payment_values, mark_not_paid
from generators.generate_timesheet import _build_timesheet
from utils.logging_utils import print_yellow


class AddonCheckResult(NamedTuple):
    period_mismatches: list
    unmapped_people: list
    report_path: Optional[str]
    checked_files: list
    unrecognized_files: list
    implausible_date_records: list  # дата далеко в майбутньому - ймовірна помилка в році книги
    missing_books: tuple = ()  # назви типів книг, яких немає, - звірено без них
    rank_mismatches: tuple = ()  # звання в ОБЛІК не те, що на Алф1 (find_rank_mismatches)
    position_mismatches: tuple = ()  # посада в ОБЛІК не та, що на Алф1 (find_position_mismatches)
    checked_days: tuple = ()  # (перший, останній) звірений день Табеля; () - жодного
    book_names: dict = {}  # {назва файлу без розширення: коротка назва книги для повідомлень}
    unticked_books: tuple = ()  # назви книг, чиїх розбіжностей не показано (користувач зняв галочку)
    stale_books: tuple = ()  # [(назва книги, день збереження)] - є розбіжності за пізніші за нього дні


def addon_files(addons_dir=ADDONS_DIR):
    """Усі книги Excel теки addons_dir (без lock-файлів Excel "~$...")."""
    return sorted(
        path for path in glob.glob(os.path.join(addons_dir, "*.xls[xm]"))
        if not os.path.basename(path).startswith("~$")
    )


def _source_file_name(path):
    """Ім'я книги без розширення - префікс "Джерело" і назва аркуша mis_match.xlsx."""
    return os.path.splitext(os.path.basename(path))[0]


class AddonContent(NamedTuple):
    records: list  # period-записи
    unmapped: list  # нерозпізнані люди Алф2 (book61)
    kind: str  # тип книги з ADDON_BOOK_KINDS
    without_bzvp: tuple = ()  # люди Алф1 без БЗВП (book61), з "source_file"
    ranks: tuple = ()  # звання людей з Алф1 (book61), з "source_file"
    positions: tuple = ()  # посади людей з Алф1 (book61), з "source_file"
    # Періоди "не на посаді" (book61: Алф1, Алф2) і дати висновків ВЛК (book61,
    # ЦВС), з "source_file" - для content/payment_eligibility.py.
    no_position: tuple = ()
    vlk_conclusions: tuple = ()


def _with_source(items, source_file):
    return tuple({**item, "source_file": source_file} for item in items)


def _read_addon(path):
    """AddonContent книги path, або None - тип книги не розпізнано (жоден з
    ADDON_BOOK_KINDS чи це взагалі не книга Excel). ОБЛІК ППП впізнається
    першою й читається потоково (content/ppp_reader.py): звичайне відкриття
    цієї книги тривало 47 с через мільйони порожніх стилізованих клітинок."""
    source_file = _source_file_name(path)
    if ppp_reader.is_ppp_book(path):
        return AddonContent(ppp_reader.read_period_records(path, source_file), [], ADDON_PPP_KIND)
    try:
        wb = addon_reader.load_addon_workbook(path)
    except (InvalidFileException, zipfile.BadZipFile):
        return None
    if addon_reader.is_book61_workbook(wb):
        return AddonContent(addon_reader.read_all_period_records(wb, source_file),
                            addon_reader.read_unmapped_alf2_people(wb), "book61",
                            _with_source(addon_reader.read_alf1_people_without_bzvp(wb), source_file),
                            _with_source(addon_reader.read_alf1_ranks(wb), source_file),
                            _with_source(addon_reader.read_alf1_positions(wb), source_file),
                            _with_source(addon_reader.read_no_position_periods(wb), source_file),
                            _with_source(addon_reader.read_vlk_conclusions(wb), source_file))
    if cvs_reader.is_cvs_workbook(wb):
        return AddonContent(cvs_reader.read_all_period_records(wb, source_file), [], "cvs",
                            vlk_conclusions=_with_source(cvs_reader.read_vlk_conclusions(wb), source_file))
    if training_journal_reader.is_training_journal_workbook(wb):
        return AddonContent(training_journal_reader.read_all_period_records(wb, source_file), [], "journal")
    if treatment_journal_reader.is_treatment_journal_workbook(wb):
        return AddonContent(treatment_journal_reader.read_all_period_records(wb, source_file), [],
                            ADDON_TREATMENT_JOURNAL_KIND)
    return None


def _restore_facts_from_reports(timesheet, report_dir, personel_list_file_name, information_unit_dir, until=None):
    """Заповнює те, чого в готовому файлі вже немає:
    timesheet.statuses_behind_numbers і statuses_behind_categories (лишилось
    тільки значення, ВД чи ППД -> 10, ШП чи ВЛК -> 10_МЕД, а зворотній
    перевірці потрібен статус за ним) і timesheet.after_hours_arrivals (звідки
    цей ППД). Розрахунок той самий, що й
    у generate_payments_timesheet, і, як і Відомість РОП/ВОП, не залежить від
    файлу (реальний output/ОБЛІК.xlsx відтворює до клітинки). Рядки обраного
    вручну файлу можуть іти інакше, тож людина шукається за ПІБ. Без рапортів
    числа лишаються без статусу й запису в книгах не потребують. until - дата,
    обрана на старті: рапорти, як і в генерації, лише по неї."""
    try:
        rebuilt, _unresolved = _build_timesheet(report_dir, personel_list_file_name, PERSONEL_LIST_SHEET_NAME, until)
    except FileNotFoundError as e:
        print_yellow(f"Числа в ОБЛІК для виплат звірено без статусів за ними: {e}")
        return
    payment_values, _skipped_files = read_payment_values(information_unit_dir)
    apply_payment_values(rebuilt, payment_values)
    mark_not_paid(rebuilt)  # статус за вписаним в ОБЛІК НеВип

    person_rows = timesheet.person_rows()
    target_rows = {row_idx: person_rows[name] for name, row_idx in rebuilt.person_rows().items() if name in person_rows}
    for behind, restored in ((rebuilt.statuses_behind_numbers, timesheet.statuses_behind_numbers),
                             (rebuilt.statuses_behind_categories, timesheet.statuses_behind_categories)):
        for (row_idx, date_value), status in behind.items():
            if row_idx in target_rows:
                restored[(target_rows[row_idx], date_value)] = status
    timesheet.after_hours_arrivals.update(
        (target_rows[row_idx], date_value) for row_idx, date_value in rebuilt.after_hours_arrivals if row_idx in target_rows
    )


def check_addon_mismatches_file(oblik_path, addon_paths=None, report_file_name=ADDON_MISMATCH_REPORT_FILE_NAME,
                                report_dir=None, personel_list_file_name=PERSONEL_LIST_FILE_NAME,
                                information_unit_dir=INFORMATION_UNIT_DIR, ignore_list=None,
                                until=None, kinds=None):
    """Звіряє готовий oblik_path (обраний користувачем чи щойно згенерований
    "Табель") з усіма книгами resources/addons (addon_paths; None -
    addon_files(), без діалогу вибору). Тип кожної книги впізнається за
    вмістом (_read_addon), а записи всіх книг складаються в одну шкалу на
    людину (content/addon_mismatch_checker.py). report_file_name пишеться,
    лише коли є що показати: розбіжність періоду чи нерозпізнаний статус
    Алф2. report_dir (index.py передає REPORT_DIR) вмикає зворотну перевірку
    чисел ОБЛІК для виплат і дні прибуття "після 17.00"
    (_restore_facts_from_reports). ignore_list (IGNORE_LISTS з НАЛАШТУВАННЯ.xlsx;
    None - constants.ADDON_MISMATCH_IGNORE_LIST) - дати людей, яких не
    показувати (drop_ignored_dates). Люди Алф1 без БЗВП
    на 30/70/100/170 - попередження (find_period_mismatches); ЗВАННЯ в ОБЛІК
    не те, що на Алф1, - таблиця "Невідповідності звання"
    (find_rank_mismatches), ПОСАДА - "Невідповідності посади"
    (find_position_mismatches). until - дата, обрана на старті: дні Табеля
    звіряються з першої колонки-дати (останній день попереднього місяця) по
    неї включно (checked_date_columns); None - усі. kinds - типи книг, позначені
    галочками (ADDON_BOOK_KINDS); None - усі. Книга без галочки все одно
    читається, лише її власних розбіжностей не показано: без її записів решта
    книг дала б хибні (заміряно 28.12.2026: без журналу обліку БП - 32 зайві
    дні за book61, без book61 - 29 за ЦВС)."""
    if ignore_list is None:
        ignore_list = constants.ADDON_MISMATCH_IGNORE_LIST
    timesheet = Timesheet(oblik_path, PERSONEL_LIST_SHEET_NAME)
    if report_dir is not None:
        _restore_facts_from_reports(timesheet, report_dir, personel_list_file_name, information_unit_dir, until)
    addons = _read_addons(addon_paths)
    ticked = set(ADDON_BOOK_KINDS if kinds is None else kinds)

    def of_ticked(records):
        return [record for record in records if addons.kind_by_file[record["source_file"]] in ticked]

    checked = [path for path in addons.checked if addons.kind_by_file[_source_file_name(path)] in ticked]
    # Алф2, Алф1 (звання, посади) - аркуші book61.
    unmapped_people = unmapped_people_in_roster(timesheet, addons.unmapped if "book61" in ticked else [])
    period_mismatches = of_ticked(drop_ignored_dates(
        find_period_mismatches(timesheet, addons.period_records, files_by_kind=addons.files_by_kind,
                               without_bzvp=addons.without_bzvp, until=until),
        ignore_list, addons.kind_by_file,
    ))
    checked_days = [date_value for _col_idx, date_value in checked_date_columns(timesheet, until)]
    rank_mismatches = find_rank_mismatches(timesheet, of_ticked(addons.ranks))
    position_mismatches = find_position_mismatches(timesheet, of_ticked(addons.positions))
    names = _book_names(addons.kind_by_file)
    saved = {_source_file_name(path): saved_on(path) for path in checked}
    ignore_keys = {kind: key for key, kind in ADDON_IGNORE_LIST_KEYS.items()}
    written_path = write_addon_mismatch_report(
        period_mismatches, unmapped_people, report_file_name,
        source_files=[_source_file_name(path) for path in checked], rank_mismatches=rank_mismatches,
        position_mismatches=position_mismatches,
        checks_by_file={source: ignore_keys.get(kind) for source, kind in addons.kind_by_file.items()},
        saved_on=saved, book_names=names,
    )
    return AddonCheckResult(period_mismatches, unmapped_people, written_path, checked, addons.unrecognized,
                            addon_reader.implausible_date_records(of_ticked(addons.period_records)),
                            _missing_books(addons.files_by_kind, set(ADDON_BOOK_KINDS) - ticked), tuple(rank_mismatches),
                            tuple(position_mismatches),
                            (checked_days[0], checked_days[-1]) if checked_days else (), names,
                            tuple(names[source] for source, kind in addons.kind_by_file.items() if kind not in ticked),
                            _stale_books(period_mismatches, saved, names))


def _stale_books(period_mismatches, saved, names):
    """AddonCheckResult.stale_books: книги, збережені раніше за дні з
    розбіжностями, - записів про них у книзі може ще не бути."""
    stale = []
    for source, day in saved.items():
        if any(record["source_file"] == source and any(date_value > day for date_value in _mismatch_days(record))
               for record in period_mismatches):
            stale.append((names[source], day))
    return tuple(stale)


def _book_names(kind_by_file):
    """{назва файлу без розширення: назва типу книги} - у повідомленнях замість
    довгих назв файлів; дві книги одного типу розрізняє назва файлу в дужках."""
    counts = Counter(kind_by_file.values())
    return {source: ADDON_BOOK_KINDS[kind] + (f" ({source})" if counts[kind] > 1 else "")
            for source, kind in kind_by_file.items()}


def _missing_books(files_by_kind, skipped_kinds=()):
    """Назви типів книг (ADDON_BOOK_KINDS, крім skipped_kinds), яких серед
    звірених немає."""
    return tuple(name for kind, name in ADDON_BOOK_KINDS.items()
                 if kind not in files_by_kind and kind not in skipped_kinds)


class AddonsContent(NamedTuple):
    period_records: list
    unmapped: list  # нерозпізнані люди Алф2
    without_bzvp: list  # люди Алф1 без БЗВП
    ranks: list  # звання людей з Алф1
    positions: list  # посади людей з Алф1
    checked: list  # розпізнані книги
    unrecognized: list  # нерозпізнані книги
    files_by_kind: dict  # {тип книги: назва першої такої}
    kind_by_file: dict  # {назва книги: її тип}
    no_position: list  # періоди "не на посаді" (book61)
    vlk_conclusions: list  # дати висновків ВЛК (book61, ЦВС)


def _read_addons(addon_paths, include_ppp=True):
    """AddonsContent усіх книг addon_paths (None - addon_files()). include_ppp
    False - книга ОБЛІК ППП пропускається зовсім (ні серед звірених, ні серед
    нерозпізнаних): звірка книг між собою порівнює періоди, а в ППП їх немає."""
    content = AddonsContent([], [], [], [], [], [], [], {}, {}, [], [])
    for path in addon_files() if addon_paths is None else addon_paths:
        if not include_ppp and ppp_reader.is_ppp_book(path):
            continue
        addon = _read_addon(path)
        if addon is None:
            content.unrecognized.append(path)
            continue
        content.period_records.extend(addon.records)
        content.unmapped.extend(addon.unmapped)
        content.without_bzvp.extend(addon.without_bzvp)
        content.ranks.extend(addon.ranks)
        content.positions.extend(addon.positions)
        content.no_position.extend(addon.no_position)
        content.vlk_conclusions.extend(addon.vlk_conclusions)
        content.checked.append(path)
        content.files_by_kind.setdefault(addon.kind, _source_file_name(path))
        content.kind_by_file[_source_file_name(path)] = addon.kind
    return content


class AddonCrossCheckResult(NamedTuple):
    conflicts: list
    report_path: Optional[str]
    checked_files: list
    unrecognized_files: list
    implausible_date_records: list  # дата далеко в майбутньому - ймовірна помилка в році книги
    missing_books: tuple = ()  # назви типів книг, яких немає, - звірено без них


def cross_check_addons(addon_paths=None, roster_path=PERSONEL_LIST_FILE_NAME,
                       report_file_name=ADDONS_CROSS_CHECK_REPORT_FILE_NAME):
    """Звіряє книги resources/addons між собою (content/addon_cross_checker.py).
    Люди й дати - з Табеля roster_path (resources/ОБЛІК.xlsx). report_file_name
    пишеться, лише коли є розбіжності."""
    timesheet = Timesheet(roster_path, PERSONEL_LIST_SHEET_NAME)
    addons = _read_addons(addon_paths, include_ppp=False)
    source_files = [_source_file_name(path) for path in addons.checked]
    conflicts = find_addon_conflicts(timesheet, addons.period_records, source_files)
    written_path = write_addon_conflicts_report(conflicts, report_file_name, source_files=source_files)
    return AddonCrossCheckResult(conflicts, written_path, addons.checked, addons.unrecognized,
                                 addon_reader.implausible_date_records(addons.period_records),
                                 _missing_books(addons.files_by_kind, skipped_kinds=(ADDON_PPP_KIND,)))
