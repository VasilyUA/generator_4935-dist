"""Один файл розбіжностей output/mis_match.xlsx для всіх звірок (рішення
користувача 15.12.2026): кожна звірка пише лише свої аркуші, а чужі
лишаються як були.

Хто чим володіє:
- "Розбіжності БЧС" - payment_mismatch_checker.write_mismatch_report;
- "Розбіжності Відомість" - rop_vop_statement.write_schedule_mismatch_report;
- "між собою - <книга>" - addon_cross_checker.write_addon_conflicts_report;
- "Рапорти підрозділів" - unit_report_checker;
- "Відомості підрозділів" - unit_schedule_checker;
- "Виплати - посада і ВЛК" - payment_eligibility (ОБЛІК для виплат: 10 тис.
  без посади, лікування понад 4 місяці без чинного строку у ВЛК чи за 100
  тис. не через поранення);
- "Ручна перевірка" і "Ручна перевірка виплат" - review_sheet (записи, які
  програма не змогла застосувати сама; завжди останні);
- усі інші аркуші (аркуш на кожну книгу addons, "Застереження") -
  addon_mismatch_checker.write_addon_mismatch_report.

Повторний запис звірки замінює лише її аркуші. Звірка без розбіжностей
прибирає свої старі аркуші; якщо аркушів не лишилося, файл видаляється.

На шапці головної таблиці кожного аркуша - фільтр
(unit_check_sheet.add_filter).

Аркуші ручної перевірки - завжди останні; відкривається книга на першому
аркуші. Окремого аркуша "Зміст" немає (рішення користувача 29.12.2026): що на
аркуші й що робити, сказано на ньому самому, а про "Ігнорувати" - ще й у
підказці клітинки."""

import io
import os

from openpyxl.cell.cell import Cell
from openpyxl.utils.cell import range_boundaries

from content.excel_compat import empty_workbook, load_workbook, save_workbook

PAYMENT_SHEET_TITLE = "Розбіжності БЧС"
SCHEDULE_SHEET_TITLE = "Розбіжності Відомість"
UNIT_REPORTS_SHEET_TITLE = "Рапорти підрозділів"
UNIT_SCHEDULES_SHEET_TITLE = "Відомості підрозділів"
PAYMENT_RULES_SHEET_TITLE = "Виплати - посада і ВЛК"
ADDON_WARNINGS_SHEET_TITLE = "Застереження"
REVIEW_SHEET_TITLE = "Ручна перевірка"
PAYMENTS_REVIEW_SHEET_TITLE = "Ручна перевірка виплат"
_LAST_SHEETS = (REVIEW_SHEET_TITLE, PAYMENTS_REVIEW_SHEET_TITLE)
CROSS_CHECK_SHEET_PREFIX = "між собою - "

_FIXED_TITLES = frozenset(
    title.lower() for title in
    (PAYMENT_SHEET_TITLE, SCHEDULE_SHEET_TITLE, UNIT_REPORTS_SHEET_TITLE, UNIT_SCHEDULES_SHEET_TITLE,
     PAYMENT_RULES_SHEET_TITLE, *_LAST_SHEETS)
)


def owns_title(title):
    """Власник одного аркуша з фіксованою назвою."""
    expected = title.lower()
    return lambda sheet_title: sheet_title.lower() == expected


def owns_cross_check(sheet_title):
    return sheet_title.lower().startswith(CROSS_CHECK_SHEET_PREFIX.lower())


def owns_addon(sheet_title):
    """Звірка з addons називає аркуші іменами книг, тож володіє всім, що не
    належить іншим звіркам."""
    return sheet_title.lower() not in _FIXED_TITLES and not owns_cross_check(sheet_title)


def _arrange_sheets(wb):
    """Аркуші ручної перевірки - в кінець; відкривається книга на першому."""
    for title in _LAST_SHEETS:
        for ws in [ws for ws in wb.worksheets if ws.title.lower() == title.lower()]:
            wb.move_sheet(ws, len(wb.worksheets) - 1 - wb.index(ws))
    # Рівно один вибраний аркуш: два вибрані Excel відкриває "групою", і тоді
    # правка одного змінює й інший.
    wb.active = 0
    for index, ws in enumerate(wb.worksheets):
        ws.sheet_view.tabSelected = index == 0


def _repeat_merged_values(ws):
    """Excel фільтрує об'єднану по вертикалі клітинку лише за першим її рядком:
    у людини, записаної двома рядками (Табель і файл), другий мав би порожні
    ПІБ та підрозділ і під фільтром зникав би. Тому в таблиці з фільтром
    значення такої клітинки лежить у кожному її рядку (видно, як і було, одне).
    openpyxl, читаючи книгу, приховані значення відкидає - тож вони вписуються
    при кожному записі."""
    if not ws.auto_filter.ref:
        return
    _first_col, header_row, _last_col, last_row = range_boundaries(ws.auto_filter.ref)
    for merged in ws.merged_cells.ranges:
        if not header_row < merged.min_row < merged.max_row <= last_row:
            continue
        value = ws.cell(merged.min_row, merged.min_col).value
        for row in range(merged.min_row + 1, merged.max_row + 1):
            # Замість MergedCell (значення не приймає) - звичайна клітинка з тим
            # самим оформленням: об'єднання лишається.
            style_array = ws.cell(row, merged.min_col)._style
            ws._cells[row, merged.min_col] = Cell(ws, row, merged.min_col, value, style_array)


def open_report_book(path, owns):
    """Книга для запису однієї звірки: наявний path без її старих аркушів
    (owns(title) - True для аркушів цієї звірки) або нова порожня книга."""
    if not os.path.exists(path):
        return empty_workbook()
    wb = _load_detached(path)
    for ws in list(wb.worksheets):
        if owns(ws.title):
            wb.remove(ws)
    return wb


def used_sheet_titles(wb):
    """Уже зайняті назви аркушів (у нижньому регістрі) - для унікальних назв
    нових аркушів (addon_mismatch_checker._sheet_title)."""
    return {ws.title.lower() for ws in wb.worksheets}


def save_report_book(wb, path):
    """Зберігає книгу й повертає path. Якщо аркушів звірок не лишилося - файл
    видаляється і повертається None."""
    if wb.worksheets:
        _arrange_sheets(wb)
        for ws in wb.worksheets:
            _repeat_merged_values(ws)
        save_workbook(wb, path)
        return path
    _remove_file(path)
    return None


def drop_own_sheets(path, owns):
    """Звірка без розбіжностей: прибирає свої старі аркуші з path, якщо вони
    там є. Чужі аркуші не чіпаються, а файл без аркушів видаляється. Завжди
    повертає None - звіту цієї звірки немає."""
    if not os.path.exists(path):
        return None
    wb = _load_detached(path)
    own_sheets = [ws for ws in wb.worksheets if owns(ws.title)]
    if not own_sheets:
        return None
    for ws in own_sheets:
        wb.remove(ws)
    save_report_book(wb, path)
    return None


def _load_detached(path):
    """Книга з копії файлу в пам'яті. openpyxl тримає відкритий файл, доки
    живе книга (незакриті потоки zip), і тоді на Windows його не можна ні
    видалити, ні перезаписати. rich_text - щоб жирні мітки блоків "Що тут /
    Що робити" чужих аркушів не злилися в простий текст."""
    with open(path, "rb") as source:
        return load_workbook(io.BytesIO(source.read()), rich_text=True)


def _remove_file(path):
    if not os.path.exists(path):
        return
    try:
        os.remove(path)
    except PermissionError as e:
        raise PermissionError(
            f"Не вдалось оновити '{path}': файл зараз відкритий в іншій програмі "
            "(напр. Excel). Закрийте його та спробуйте ще раз."
        ) from e
