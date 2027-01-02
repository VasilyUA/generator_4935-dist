"""Новий місяць (прохання користувача 28.12.2026): resources/ОБЛІК.xlsx на
наступний місяць замість ручної підготовки в Excel.

Дати - останній день минулого місяця (базова колонка) і всі дні нового. У
базовій - статус кожного на той день, як його дає стройовий ОБЛІК: рапорти й
вписане вручну (_build_timesheet), а не файл з output/, який міг застаріти.
Решта днів порожня, колонки підстав лишаються.

Спершу все копіюється в resources/архів/РРРР-ММ, і лише коли копія ціла,
змінюється хоч один робочий файл. Рапорти й відомості минулого місяця з робочих
тек прибираються (вони вже в архіві), крім тих, що потрібні новому: інакше
їхні зміни, яких немає серед дат нового ОБЛІК, заповнили б аркуш "Ручна
перевірка"."""

import calendar
import filecmp
import glob
import os
import shutil
from datetime import date, datetime, timedelta
from typing import NamedTuple

from openpyxl.worksheet.cell_range import CellRange

from constants import (
    ARCHIVE_DIR,
    MONTH_NAMES_NOMINATIVE_UPPER,
    OUTPUT_DIR,
    PERSONEL_LIST_FILE_NAME,
    PERSONEL_LIST_SHEET_NAME,
    PIB_COLUMN_NAME,
    REPORT_DIR,
    REPORT_UNIT_DIR,
    RESOURCES_DIR,
    ROZP_STATUS,
    SCHEDULE_DIR,
    SCHEDULE_UNIT_DIR,
    TRANSFER_STATUSES,
)
from content.daily_report_reader import report_date_from_filename, report_dates
from content.excel_compat import load_workbook
from content.oblik_timesheet import Timesheet, normalize_name
from generators.generate_timesheet import _build_timesheet
from utils.backup import copy_resources_and_output, long_path

# Хто наступного місяця в ОБЛІК уже не потрібен. Список лише пропонується:
# кого справді прибрати, підтверджує користувач.
_GONE_STATUSES = ("Звіль", "ЗВІЛЬНЕНИЙ", "Загиб", "Смерть", *TRANSFER_STATUSES)
# Показуються теж, але без галочки: частина лишається в ОБЛІК.
_ASKED_STATUSES = (ROZP_STATUS,)
# Відомість ВОП-РОП за день D має в назві D+1 (content/schedule_reader.py).
_SCHEDULE_DAY_OFFSET = timedelta(days=1)
# Звірка рапортів підрозділів заглядає на кілька днів назад
# (unit_report_checker._LOOKBACK_DAYS), тож останній тиждень лишається.
_UNIT_DAYS_KEPT = timedelta(days=7)


class LeavingPerson(NamedTuple):
    pib: str
    status: str
    is_gone: bool  # чи пропонувати прибрати (галочка стоїть одразу)


class NewMonthResult(NamedTuple):
    archive_dir: str
    people: int  # скільки людей у новому ОБЛІК
    removed: list  # ПІБ прибраних
    locked_files: list  # старі файли, які не вдалося прибрати (відкриті)


def month_text(day):
    """"грудень 2026"."""
    return f"{MONTH_NAMES_NOMINATIVE_UPPER[day.month].lower()} {day.year}"


def oblik_days(oblik_path=PERSONEL_LIST_FILE_NAME, sheet_name=PERSONEL_LIST_SHEET_NAME):
    """(перша, остання) дата заголовка ОБЛІК або None, якщо файлу, аркуша чи дат
    немає: про це скаже сама генерація."""
    if not os.path.isfile(oblik_path):
        return None
    wb = load_workbook(oblik_path, read_only=True)
    try:
        if sheet_name not in wb.sheetnames:
            return None
        header = next(wb[sheet_name].iter_rows(max_row=1, values_only=True), ())
    finally:
        wb.close()
    days = [value.date() if isinstance(value, datetime) else value for value in header if isinstance(value, date)]
    return (min(days), max(days)) if days else None


def days_without_report(first_day, last_day, report_dir=REPORT_DIR):
    """Дні після first_day по last_day, за які в теці немає рапорту."""
    known = set(report_dates(report_dir))
    days = (first_day + timedelta(days=number) for number in range(1, (last_day - first_day).days + 1))
    return [day for day in days if day not in known]


def closed_month_timesheet(last_day, oblik_path=PERSONEL_LIST_FILE_NAME, sheet_name=PERSONEL_LIST_SHEET_NAME,
                           report_dir=REPORT_DIR):
    """Стройовий табель минулого місяця, заповнений по last_day, у пам'яті:
    той самий розрахунок, що й у генерації (_build_timesheet)."""
    return _build_timesheet(report_dir, oblik_path, sheet_name, last_day)[0]


def _status_key(status):
    return " ".join(str(status or "").split()).rstrip(".").casefold()


def leaving_people(timesheet):
    """[LeavingPerson] у порядку Табеля: на останній день звільнені, переведені,
    загиблі й виведені в розпорядження."""
    last_col = timesheet.date_columns[-1][0]
    pib_col = timesheet.label_columns[PIB_COLUMN_NAME]
    gone = {_status_key(status) for status in _GONE_STATUSES}
    asked = {_status_key(status) for status in _ASKED_STATUSES}
    people = []
    for row_idx in sorted(timesheet.person_rows().values()):
        status = timesheet.ws.cell(row=row_idx, column=last_col).value
        key = _status_key(status)
        if key in gone or key in asked:
            people.append(LeavingPerson(timesheet.ws.cell(row=row_idx, column=pib_col).value, status, key in gone))
    return people


def _archive(last_day, resources_dir, output_dir, archive_root):
    """Копія resources і output у archive_root/РРРР-ММ (зайнято - "РРРР-ММ (2)").
    Доки копія не повна, тека зветься "... (копіюється)", а після збою
    прибирається: недокопійований архів не сплутати зі справжнім."""
    name, number = f"{last_day:%Y-%m}", 1
    while os.path.exists(os.path.join(archive_root, name)):
        number += 1
        name = f"{last_day:%Y-%m} ({number})"
    target, unfinished = os.path.join(archive_root, name), os.path.join(archive_root, f"{name} (копіюється)")
    shutil.rmtree(long_path(unfinished), ignore_errors=True)
    try:
        copy_resources_and_output(unfinished, resources_dir, output_dir, skip=(os.path.basename(archive_root), ".ocr"))
        os.rename(unfinished, target)
    except OSError:
        shutil.rmtree(long_path(unfinished), ignore_errors=True)
        raise
    return target


def _write_oblik(timesheet, removed, last_day, oblik_path, archived_oblik):
    """Табель нового місяця з табеля минулого - у oblik_path. Спершу весь файл
    пишеться поруч, а збій останнього кроку повертає ОБЛІК з архіву. Просто
    підмінити файл (os.replace) не можна: openpyxl тримає його відкритим, доки
    живе книга."""
    ws = timesheet.ws
    last_col = timesheet.date_columns[-1][0]
    rows = timesheet.person_rows()
    statuses = {row_idx: ws.cell(row=row_idx, column=last_col).value for row_idx in rows.values()}

    first_day = last_day + timedelta(days=1)
    days = [last_day] + [first_day.replace(day=number)
                         for number in range(1, calendar.monthrange(first_day.year, first_day.month)[1] + 1)]
    timesheet.set_days(days)
    base_col = timesheet.date_columns[0][0]
    for row_idx in range(2, ws.max_row + 1):
        for col_idx, _day in timesheet.date_columns:
            timesheet.write_status(row_idx, col_idx, statuses.get(row_idx) if col_idx == base_col else None)

    ws.auto_filter.filterColumn = []  # фільтр минулого місяця ховав би людей
    ws.auto_filter.sortState = None
    for dimension in ws.row_dimensions.values():
        dimension.hidden = False
    for row_idx in sorted((rows[name] for name in removed if name in rows), reverse=True):
        ws.delete_rows(row_idx)
    if ws.auto_filter.ref:
        cells = CellRange(ws.auto_filter.ref)
        ws.auto_filter.ref = CellRange(min_col=cells.min_col, max_col=cells.max_col, min_row=cells.min_row,
                                       max_row=max(ws.max_row, cells.min_row)).coord

    unfinished = f"{oblik_path}.новий.xlsx"
    try:
        timesheet.save(unfinished)
        try:
            shutil.copyfile(unfinished, oblik_path)
        except OSError:
            shutil.copyfile(archived_oblik, oblik_path)
            raise
    finally:
        if os.path.exists(unfinished):
            os.remove(unfinished)


def _old_files(last_day, report_dir, schedule_dir):
    """Рапорти до last_day і відомості за дні до last_day (дата - в назві).
    Рапорт за last_day потрібен і новому місяцю: у ньому бувають зміни з 1-го
    числа й прибуття "після 17.00"."""
    for folder, first_needed in ((report_dir, last_day), (schedule_dir, last_day + _SCHEDULE_DAY_OFFSET)):
        for path in sorted(glob.glob(os.path.join(folder, "*"))):
            day = report_date_from_filename(path)
            if os.path.isfile(path) and day is not None and day < first_needed:
                yield path


def _old_day_folders(last_day, *roots):
    """Теки ДД.ММ.РРРР документів підрозділів минулого місяця, крім останніх."""
    for root in roots:
        for path in sorted(glob.glob(os.path.join(root, "*"))):
            day = report_date_from_filename(path)
            if os.path.isdir(path) and day is not None and day < last_day - _UNIT_DAYS_KEPT:
                yield path


def _archived_path(path, resources_dir, archive_dir):
    return long_path(os.path.join(archive_dir, "resources", os.path.relpath(path, resources_dir)))


def _is_archived(path, resources_dir, archive_dir):
    """Чи є в архіві точно такий самий файл."""
    copied = _archived_path(path, resources_dir, archive_dir)
    return os.path.isfile(copied) and filecmp.cmp(long_path(path), copied, shallow=False)


def _clean_old_files(last_day, resources_dir, archive_dir, report_dir, schedule_dir, unit_dirs):
    """Прибирає старі файли, які вже є в архіві. Повертає ті, що лишились
    (відкриті в іншій програмі чи без копії в архіві)."""
    left = []
    paths = list(_old_files(last_day, report_dir, schedule_dir))
    folders = list(_old_day_folders(last_day, *unit_dirs))
    for folder in folders:
        paths += [os.path.join(root, name) for root, _dirs, names in os.walk(folder) for name in names]
    for path in paths:
        try:
            if not _is_archived(path, resources_dir, archive_dir):
                left.append(path)
                continue
            os.remove(path)
        except OSError:
            left.append(path)
    for folder in folders:
        for root, _dirs, _names in os.walk(folder, topdown=False):
            try:
                os.rmdir(root)
            except OSError:  # не порожня: файл лишився
                pass
    return left


def prepare_new_month(timesheet, removed=(), oblik_path=PERSONEL_LIST_FILE_NAME, resources_dir=RESOURCES_DIR,
                      output_dir=OUTPUT_DIR, archive_root=ARCHIVE_DIR, report_dir=REPORT_DIR, schedule_dir=SCHEDULE_DIR,
                      unit_dirs=(REPORT_UNIT_DIR, SCHEDULE_UNIT_DIR)):
    """Архів минулого місяця, тоді новий ОБЛІК і чисті робочі теки. timesheet -
    closed_month_timesheet; removed - ПІБ, яких не переносити. Збій до
    запису ОБЛІК (OSError, зокрема PermissionError з поясненням) лишає всі
    робочі файли як були."""
    last_day = timesheet.date_columns[-1][1]
    try:
        with open(oblik_path, "r+b"):
            pass
    except PermissionError as e:
        raise PermissionError(f"Файл '{oblik_path}' зараз відкритий в іншій програмі (напр. Excel). Закрийте його та "
                              "спробуйте ще раз - нічого не змінено.") from e
    archive_dir = _archive(last_day, resources_dir, output_dir, archive_root)
    archived_oblik = _archived_path(oblik_path, resources_dir, archive_dir)
    if not _is_archived(oblik_path, resources_dir, archive_dir):
        raise OSError(f"Копія ОБЛІК у {archive_dir} не збіглася з {oblik_path} - новий місяць не підготовлено.")

    names = {normalize_name(name) for name in removed}
    pib_col = timesheet.label_columns[PIB_COLUMN_NAME]
    removed_names = [timesheet.ws.cell(row=row_idx, column=pib_col).value
                     for name, row_idx in timesheet.person_rows().items() if name in names]
    _write_oblik(timesheet, names, last_day, oblik_path, archived_oblik)
    left = _clean_old_files(last_day, resources_dir, archive_dir, report_dir, schedule_dir, unit_dirs)
    return NewMonthResult(archive_dir, len(Timesheet(oblik_path, timesheet.ws.title).person_rows()), removed_names, left)


def archived_month(day, archive_root=ARCHIVE_DIR):
    """Найновіша тека архіву за місяць дати day або None."""
    found = [path for path in glob.glob(os.path.join(glob.escape(archive_root), f"{day:%Y-%m}*"))
             if os.path.isdir(path) and not path.endswith("(копіюється)")]
    return max(found, key=os.path.getmtime) if found else None
