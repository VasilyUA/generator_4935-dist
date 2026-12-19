"""Один файл розбіжностей output/mis_match.xlsx для всіх звірок (рішення
користувача 15.12.2026): кожна звірка пише лише свої аркуші, а чужі
лишаються як були.

Хто чим володіє:
- "Розбіжності БЧС" - payment_mismatch_checker.write_mismatch_report;
- "Розбіжності Відомість" - rop_vop_statement.write_schedule_mismatch_report;
- "між собою - <книга>" - addon_cross_checker.write_addon_conflicts_report;
- "Рапорти підрозділів" - unit_report_checker;
- "Відомості підрозділів" - unit_schedule_checker;
- усі інші аркуші (аркуш на кожну книгу addons, "Застереження") -
  addon_mismatch_checker.write_addon_mismatch_report.

Повторний запис звірки замінює лише її аркуші. Звірка без розбіжностей
прибирає свої старі аркуші; якщо аркушів не лишилося, файл видаляється."""

import io
import os

from content.excel_compat import empty_workbook, load_workbook, save_workbook

PAYMENT_SHEET_TITLE = "Розбіжності БЧС"
SCHEDULE_SHEET_TITLE = "Розбіжності Відомість"
UNIT_REPORTS_SHEET_TITLE = "Рапорти підрозділів"
UNIT_SCHEDULES_SHEET_TITLE = "Відомості підрозділів"
CROSS_CHECK_SHEET_PREFIX = "між собою - "

_FIXED_TITLES = frozenset(
    title.lower() for title in
    (PAYMENT_SHEET_TITLE, SCHEDULE_SHEET_TITLE, UNIT_REPORTS_SHEET_TITLE, UNIT_SCHEDULES_SHEET_TITLE)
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
    """Зберігає книгу й повертає path. Якщо аркушів не лишилося - файл
    видаляється і повертається None."""
    if wb.worksheets:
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
    видалити, ні перезаписати."""
    with open(path, "rb") as source:
        return load_workbook(io.BytesIO(source.read()))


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
