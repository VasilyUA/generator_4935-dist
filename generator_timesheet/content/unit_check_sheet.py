"""Оформлення аркушів "Рапорти підрозділів" і "Відомості підрозділів"
(mis_match.xlsx): заголовок і таблиці одна під одною, у стилі інших звітів
розбіжностей (шапка - білим на темно-бірюзовому, межі, червона/зелена/сіра
заливка)."""

from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

FONT = Font(name="Times New Roman", size=12)
BOLD_FONT = Font(name="Times New Roman", size=12, bold=True)
TITLE_FONT = Font(name="Times New Roman", size=14, bold=True)
HEADER_FONT = Font(name="Bahnschrift Light SemiCondensed", size=12, bold=True, color="FFFFFFFF")
HEADER_FILL = PatternFill(start_color="FF035C6B", end_color="FF035C6B", fill_type="solid")
MATCH_FILL = PatternFill(start_color="FFC6EFCE", end_color="FFC6EFCE", fill_type="solid")
MISMATCH_FILL = PatternFill(start_color="FFFFC7CE", end_color="FFFFC7CE", fill_type="solid")
WARNING_FILL = PatternFill(start_color="FFFFEB9C", end_color="FFFFEB9C", fill_type="solid")
NOT_COMPARED_FILL = PatternFill(start_color="FFF2F2F2", end_color="FFF2F2F2", fill_type="solid")
_THIN = Side(style="thin")
BORDER = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
HEADER_ALIGNMENT = Alignment(horizontal="center", vertical="center", wrap_text=True)


def write_title(ws, row, text, font=TITLE_FONT):
    """Рядок-заголовок; повертає номер наступного рядка."""
    cell = ws.cell(row=row, column=1, value=text)
    cell.font = font
    cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=False)
    return row + 1


def write_table(ws, row, headers, rows, fill=None, centered=()):
    """Таблиця з шапкою headers і рядками rows (списки значень). fill(i, j,
    значення) - заливка клітинки (None - без заливки); centered - номери
    колонок (з 0) по центру. Повертає номер рядка після таблиці й
    порожнього рядка."""
    for col, header in enumerate(headers, start=1):
        cell = ws.cell(row=row, column=col, value=header)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = HEADER_ALIGNMENT
        cell.border = BORDER
    for row_index, values in enumerate(rows):
        for col_index, value in enumerate(values):
            cell = ws.cell(row=row + 1 + row_index, column=col_index + 1, value=value)
            cell.font = FONT
            cell.border = BORDER
            cell.alignment = CENTER if col_index in centered else LEFT
            chosen = fill(row_index, col_index, value) if fill else None
            if chosen is not None:
                cell.fill = chosen
    return row + len(rows) + 2


def set_widths(ws, widths):
    for col, width in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(col)].width = width
