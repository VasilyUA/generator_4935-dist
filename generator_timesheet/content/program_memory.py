"""Пам'ять програми - аркуш "Пам'ять програми" книги НАЛАШТУВАННЯ.xlsx:
галочки списку питань index.py (прохання користувача 28.12.2026: "я не хочу щоб
це зберігалось окремими файлами json").

Аркуш пише лише програма - щоразу заново; решта книги лишається, як була.
Рядок впізнається за прихованими колонками, тож вставлені чи пересунуті рядки
не заважають."""

import os

from content.excel_compat import load_workbook
from content.unit_check_sheet import finish_sheet, set_widths, write_heading, write_section
from utils import settings_book as sb

MEMORY_SHEET = "Пам'ять програми"
_TICK = "галочка"
_OLD_ANSWER = "рішення"  # рядки колишнього аркуша "Що вирішити" - при наступному записі зникають
_WIDTHS = [60, 14]
_KIND_COL, _CODE_COL = 8, 9  # приховані: що за рядок і чий він


def load_memory(path):
    """(галочки {значення: назва}, чи є на аркуші колишні рішення); книги чи
    аркуша немає, чи прочитати не вдалося - порожньо."""
    ticks, outdated = {}, False
    if not os.path.exists(path):
        return ticks, outdated
    try:
        with open(path, "rb") as handle:
            wb = load_workbook(handle, read_only=True, data_only=True)
            rows = list(wb[MEMORY_SHEET].iter_rows(max_col=_CODE_COL, values_only=True)) \
                if MEMORY_SHEET in wb.sheetnames else []
            wb.close()
    except Exception:  # noqa: BLE001 - пошкоджена книга не має спиняти генерацію
        return ticks, outdated
    for row in rows:
        row += (None,) * (_CODE_COL - len(row))
        kind, code = row[_KIND_COL - 1], row[_CODE_COL - 1]
        if kind == _TICK and code:
            ticks[code] = row[0]
        outdated = outdated or kind == _OLD_ANSWER
    return ticks, outdated


def save_memory(path, ticks):
    """Переписує аркуш MEMORY_SHEET книги path. Повертає False, якщо записати
    не вдалося (книга відкрита в Excel чи її немає)."""
    if not os.path.exists(path):
        return False
    try:
        wb = sb.load_editable(path)
        before = _other_sheets(wb)
        if MEMORY_SHEET in wb.sheetnames:
            wb.remove(wb[MEMORY_SHEET])
        _write_sheet(wb.create_sheet(MEMORY_SHEET), ticks)
        # Замінюється, лише коли решта аркушів прочитана назад такою самою.
        return sb.save_checked(wb, path, lambda saved: _other_sheets(sb.load_editable(saved)) == before)
    except Exception:  # noqa: BLE001 - пам'ять не важливіша за генерацію
        return False


def _other_sheets(wb):
    return {ws.title: {cell.coordinate: cell.value for row in ws.iter_rows() for cell in row if cell.value is not None}
            for ws in wb.worksheets if ws.title != MEMORY_SHEET}


def _write_sheet(ws, ticks):
    row = write_heading(ws, MEMORY_SHEET, "Пише програма.")
    row = write_section(ws, row, "Галочки списку питань", "Позначене минулого разу.", _WIDTHS)
    for line, (code, label) in enumerate(ticks.items(), start=row):
        ws.cell(row=line, column=1, value=label)
        ws.cell(row=line, column=_KIND_COL, value=_TICK)
        ws.cell(row=line, column=_CODE_COL, value=code)

    set_widths(ws, _WIDTHS)
    for column in "HI":
        ws.column_dimensions[column].hidden = True
    finish_sheet(ws)
