"""Аркуші "Ручна перевірка" й "Ручна перевірка виплат" mis_match.xlsx -
записи рапортів і файлів, які програма не змогла застосувати сама (прохання
користувача 29.12.2026: не окремими .txt, а аркушами).

Біля запису з ПІБ і датою - "Ігнорувати": перевірений запис програма вписує в
"Без ручної перевірки" НАЛАШТУВАННЯ.xlsx і більше не показує."""

from content import ignore_marks
from content.excel_compat import load_workbook
from content.mismatch_workbook import drop_own_sheets, open_report_book, owns_title, save_report_book
from content.oblik_timesheet import normalize_name
from content.report_pib_column import pib_column_width
from content.status_names import to_display
from content.unit_check_sheet import (
    CENTER,
    LINE_HEIGHT,
    finish_sheet,
    lines_needed,
    people_count,
    set_widths,
    style,
    write_heading,
    write_note,
    write_table,
)

_HEADERS = ["Дата", "ПІБ", ignore_marks.HEADER, "Що перевірити", "Статус", "Текст рапорту"]
_WIDTHS = [12, None, ignore_marks.WIDTH, 60, 16, 60]
_DATE_COL, _PIB_COL, _IGNORE_COL, _REASON_COL = 1, 2, 3, 4


def _row(item):
    day = item.get("report_date")
    status = item.get("status")
    return [day, item.get("pib_raw") or "", None, item["reason"], to_display(status) if status else "",
            item.get("raw_text") or ""]


def _key(day, pib, reason):
    day = getattr(day, "date", lambda: day)()  # з файлу дата - datetime
    return day, normalize_name(pib or ""), " ".join(str(reason or "").split())


def listed(path, title):
    """{(дата, ПІБ, що перевірити)} записів аркуша title файлу path - щоб
    другий аркуш їх не повторював; аркуша немає - порожньо."""
    try:
        workbook = load_workbook(path, read_only=True, data_only=True)
    except (OSError, ValueError, KeyError):
        return set()
    try:
        if title not in workbook.sheetnames:
            return set()
        rows = workbook[title].iter_rows(max_col=ignore_marks.META_COL, values_only=True)
        return {_key(row[_DATE_COL - 1], row[_PIB_COL - 1], row[_REASON_COL - 1])
                for row in rows if row[ignore_marks.META_COL - 1]}
    finally:
        workbook.close()


def not_listed(items, path, title):
    """Записи items, яких ще немає на аркуші title файлу path."""
    seen = listed(path, title)
    return [item for item in items if _key(item.get("report_date"), item.get("pib_raw"), item["reason"]) not in seen]


def write_review_sheet(title, items, path):
    """Аркуш title у path (mis_match.xlsx) - по рядку на запис items (reason,
    report_date, pib_raw, status, raw_text). Записів немає - старий аркуш
    прибирається й повертається None."""
    owns = owns_title(title)
    if not items:
        return drop_own_sheets(path, owns)
    widths = list(_WIDTHS)
    widths[_PIB_COL - 1] = pib_column_width(item.get("pib_raw") or "" for item in items)
    wb = open_report_book(path, owns)
    ws = wb.create_sheet(title)
    people = len({normalize_name(item["pib_raw"]) for item in items if item.get("pib_raw")})
    row = write_heading(ws, title, f"Записів: {len(items)}" + (f" · {people_count(people)}" if people else ""))
    row = write_note(ws, row, [
        ("Що тут.", "Те, що програма не змогла застосувати сама."),
        ("Що робити.", "Перевірте запис і за потреби впишіть статус в ОБЛІК.xlsx. Перевірене - «Ігнорувати» → «так», "
                       "збережіть і закрийте файл: цей і решта записів людини за цю дату більше не з'являться."),
    ], widths)
    rows = sorted((_row(item) for item in items), key=lambda values: (str(values[0] or ""), values[1].casefold()))
    write_table(ws, row, _HEADERS, rows, centered=(_DATE_COL - 1, 4))
    for line, values in enumerate(rows, start=row + 1):
        day = values[_DATE_COL - 1]
        if day:
            ws.cell(row=line, column=_DATE_COL).number_format = "DD.MM.YYYY"
        ws.row_dimensions[line].height = max(
            lines_needed(value, width) for value, width in zip(values[_REASON_COL - 1:], widths[_REASON_COL - 1:])
        ) * LINE_HEIGHT + 3
        ignore_marks.add_choice(ws, line, _IGNORE_COL, name=values[_PIB_COL - 1], check="",
                                days=[day] if day else [], table=ignore_marks.REVIEW_TABLE)
        style(ws.cell(row=line, column=_DATE_COL), alignment=CENTER)
    set_widths(ws, widths)
    finish_sheet(ws)
    return save_report_book(wb, path)
