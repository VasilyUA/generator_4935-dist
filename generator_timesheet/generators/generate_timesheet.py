import glob
import os

import constants
import content.information_unit_reader as iur
from constants import (
    LEGACY_TRANSFER_STATUS,
    MISMATCH_REPORT_FILE_NAME,
    OUTPUT_FILE_NAME,
    PERSONEL_LIST_FILE_NAME,
    PERSONEL_LIST_SHEET_NAME,
    PIB_COLUMN_NAME,
    REPORT_DIR,
    TRANSFER_TO_BRIGADE_STATUS,
    TRANSFER_TO_OTHER_UNIT_STATUS,
)
from content.daily_report_reader import extract_status_events, report_date_from_filename
from content.mismatch_workbook import REVIEW_SHEET_TITLE
from content.oblik_timesheet import Timesheet, apply_events, normalize_name
from content.review_sheet import not_listed, write_review_sheet
from utils.logging_utils import print_green, print_yellow


def _build_timesheet(report_dir, personel_list_file_name, personel_list_sheet_name, until=None):
    """Читає рапорти й застосовує події. Повертає (timesheet, unresolved) -
    ще не збережений табель і без записаного звіту. Спільна основа для
    generate_timesheet і generate_payments_timesheet.

    until - дата, обрана на старті index.py: рапорти пізніших дат не читаються,
    тож табель заповнено по неї, а далі клітинки порожні (рішення користувача -
    одна дата на все; реальний випадок: обрано 22.12, а в resources/report
    лишився рапорт 23.12 з попереднього запуску, і на ручну перевірку
    потрапляли записи за 23.12). None - усі рапорти."""
    # Lock-файли Word ("~$...") пропускаємо: коли сьогоднішній рапорт відкритий
    # у Word, з назви такого файлу ("~$.08.2026 - щоденний рапорт.docx") дату
    # не прочитати, і він хибно потрапляв у "не вдалося визначити дату", хоча
    # сам рапорт є.
    report_paths = [
        path for path in glob.glob(os.path.join(report_dir, "*.docx"))
        if not iur._is_office_lock_file(path)
    ]
    if not report_paths:
        raise FileNotFoundError(f"У теці {report_dir} не знайдено жодного .docx рапорту.")

    unresolved = []
    dated_reports = []
    for path in report_paths:
        report_date = report_date_from_filename(path)
        if report_date is None:
            unresolved.append({"reason": f"Не вдалося визначити дату з назви файлу {path}.", "report_date": None})
            continue
        if until is not None and report_date > until:
            continue
        dated_reports.append((report_date, path))
    if not dated_reports and until is not None:
        raise FileNotFoundError(f"У теці {report_dir} немає рапортів по {until:%d.%m.%Y} включно.")
    dated_reports.sort()

    all_events = []
    for report_date, path in dated_reports:
        events, report_unresolved = extract_status_events(path)
        all_events.extend(events)
        unresolved.extend(report_unresolved)

    timesheet = Timesheet(personel_list_file_name, personel_list_sheet_name)
    unresolved.extend(_legacy_transfer_cells(timesheet))
    unresolved.extend(apply_events(timesheet, all_events, [d for d, _ in dated_reports]))
    return timesheet, unresolved


def _legacy_transfer_cells(timesheet):
    """Статусу "ПРВД" більше немає - замість нього ПРВДБ і ПРВДВЧ. Для
    вручну вписаного в resources/ОБЛІК.xlsx "ПРВД" (перша така дата людини) -
    нагадування замінити, бо з нього не видно, куди людину переведено."""
    pib_col = timesheet.label_columns[PIB_COLUMN_NAME]
    reminders = []
    for row_idx in timesheet.person_rows().values():
        for col_idx, date_value in timesheet.date_columns:
            value = timesheet.ws.cell(row=row_idx, column=col_idx).value
            if isinstance(value, str) and value.strip().upper() == LEGACY_TRANSFER_STATUS:
                reminders.append({
                    "reason": (
                        f"Статус \"{LEGACY_TRANSFER_STATUS}\" більше не використовується - замініть у "
                        f"{timesheet.file_path} на \"{TRANSFER_TO_BRIGADE_STATUS}\" (переведений у підрозділи "
                        f"бригади) чи \"{TRANSFER_TO_OTHER_UNIT_STATUS}\" (в іншу військову частину)."
                    ),
                    "pib_raw": timesheet.ws.cell(row=row_idx, column=pib_col).value,
                    "report_date": date_value,
                })
                break
    return reminders


def _without_excluded_pairs(unresolved, exclude_pairs):
    """Прибирає записи, чия пара (ПІБ, дата) є в exclude_pairs. ПІБ
    порівнюється через normalize_name, як і ПІБ табеля, дата - report_date (та,
    що в дужках [дд.мм.рррр] у рядку файлу). Той самий ПІБ на іншу дату
    лишається; запис без ПІБ чи без дати жодній парі не відповідає."""
    excluded = {(normalize_name(name), day) for day, name in exclude_pairs}
    return [
        item for item in unresolved
        if (normalize_name(item.get("pib_raw") or ""), item.get("report_date")) not in excluded
    ]


def _finish(timesheet, unresolved, output_file_name, mismatch_report_file_name=None, exclude_pairs=(),
            review_title=REVIEW_SHEET_TITLE, listed_on=None):
    """Зберігає табель і, якщо після exclude_pairs лишилось що перевіряти,
    аркуш review_title у mismatch_report_file_name (content/review_sheet.py;
    None - mis_match.xlsx поруч із табелем). listed_on - назва аркуша, записи
    якого тут не повторювати (виплати - після "Ручна перевірка" табеля).
    exclude_pairs - пари (дата, ПІБ) з НАЛАШТУВАННЯ.xlsx "Без ручної
    перевірки"; вони прибираються і з аркуша, і з результату."""
    unresolved = _without_excluded_pairs(unresolved, exclude_pairs)
    timesheet.save(output_file_name)
    if mismatch_report_file_name is None:
        mismatch_report_file_name = os.path.join(os.path.dirname(output_file_name),
                                                 os.path.basename(MISMATCH_REPORT_FILE_NAME))
    shown = unresolved
    if listed_on:
        shown = not_listed(unresolved, mismatch_report_file_name, listed_on)
    path = write_review_sheet(review_title, shown, mismatch_report_file_name)
    if shown:
        print_yellow(f"Записів для ручної перевірки: {len(shown)}", f"{path}, аркуш «{review_title}»")
    print_green(f"Готово: {output_file_name}")
    return output_file_name, unresolved


def generate_timesheet(
    report_dir=REPORT_DIR,
    personel_list_file_name=PERSONEL_LIST_FILE_NAME,
    personel_list_sheet_name=PERSONEL_LIST_SHEET_NAME,
    output_file_name=OUTPUT_FILE_NAME,
    mismatch_report_file_name=None,
    until=None,
):
    """Будує output_file_name - копію personel_list_file_name з заповненими
    колонками-датами за щоденними рапортами (.docx) з report_dir. Для кожної
    людини й дати: новий статус, якщо рапорт цієї дати повідомляє про зміну,
    інакше - статус попередньої дати. Повертає (output_path, unresolved);
    unresolved - і аркуш "Ручна перевірка" mismatch_report_file_name (None -
    mis_match.xlsx поруч із табелем; порожній список - усе застосовано без
    зауважень, аркуша немає). until - дата, обрана на старті: пізніші рапорти
    не читаються."""
    timesheet, unresolved = _build_timesheet(report_dir, personel_list_file_name, personel_list_sheet_name, until)
    return _finish(timesheet, unresolved, output_file_name, mismatch_report_file_name,
                   exclude_pairs=constants.REVIEW_EXCLUDE_PAIRS)


if __name__ == "__main__":  # pragma: no cover
    generate_timesheet()
