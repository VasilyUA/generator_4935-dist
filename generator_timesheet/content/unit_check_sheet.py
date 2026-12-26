"""Оформлення аркушів mis_match.xlsx для звичайного користувача - "Рапорти
підрозділів", "Відомості підрозділів", "Виплати - посада і ВЛК" і "Зміст"
(прохання користувача 22.12.2026: "більш читабельно, приємніше й
зрозуміліше"): угорі - заголовок, підсумок одним рядком і блок "Що тут / Що
робити", далі розділи з поясненням і таблицею. Шапка таблиць - білим на
темно-бірюзовому, межі, червона/зелена/сіра заливка - як в інших звітах
розбіжностей; без сітки аркуша, друк - альбомно на ширину сторінки."""

import textwrap

from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.hyperlink import Hyperlink
from openpyxl.worksheet.properties import PageSetupProperties

FONT_NAME = "Times New Roman"
TEAL = "FF035C6B"
FONT = Font(name=FONT_NAME, size=12)
BOLD_FONT = Font(name=FONT_NAME, size=12, bold=True)
TITLE_FONT = Font(name=FONT_NAME, size=16, bold=True, color=TEAL)
SUBTITLE_FONT = Font(name=FONT_NAME, size=12, italic=True, color="FF595959")
SECTION_FONT = Font(name=FONT_NAME, size=13, bold=True, color=TEAL)
HINT_FONT = Font(name=FONT_NAME, size=11, italic=True, color="FF595959")
# Другорядне (звідки взято, назва файлу, збіг): видно, але не відволікає.
MUTED_FONT = Font(name=FONT_NAME, size=11, color="FF7F7F7F")
LINK_FONT = Font(name=FONT_NAME, size=12, color="FF0563C1", underline="single")
HEADER_FONT = Font(name="Bahnschrift Light SemiCondensed", size=12, bold=True, color="FFFFFFFF")
HEADER_FILL = PatternFill(start_color=TEAL, end_color=TEAL, fill_type="solid")
NOTE_FILL = PatternFill(start_color="FFEEF5F6", end_color="FFEEF5F6", fill_type="solid")
MATCH_FILL = PatternFill(start_color="FFC6EFCE", end_color="FFC6EFCE", fill_type="solid")
MISMATCH_FILL = PatternFill(start_color="FFFFC7CE", end_color="FFFFC7CE", fill_type="solid")
WARNING_FILL = PatternFill(start_color="FFFFEB9C", end_color="FFFFEB9C", fill_type="solid")
NOT_COMPARED_FILL = PatternFill(start_color="FFF2F2F2", end_color="FFF2F2F2", fill_type="solid")
_THIN = Side(style="thin")
BORDER = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
NO_BORDER = Border()
# Блок "Що тут / Що робити" - бірюзова смуга ліворуч.
_NOTE_BORDER = Border(left=Side(style="thick", color=TEAL))
LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)
TOP_LEFT = Alignment(horizontal="left", vertical="top", wrap_text=True)
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
HEADER_ALIGNMENT = Alignment(horizontal="center", vertical="center", wrap_text=True)
LINE_HEIGHT = 15.75  # Times New Roman 12
_NOTE_PADDING = 8  # пт - щоб текст блоку не прилипав до країв
_ROW_PADDING = 3  # пт - щоб останній рядок тексту клітинки не різала межа


def lines_needed(text, width):
    """Скільки рядків займе текст у клітинці ширини width (з переносом за
    словами, як в Excel; оцінка із запасом - Times New Roman 12 трохи ширший за
    одиницю ширини)."""
    chars = max(1, int(width) - 1)
    return sum(max(1, len(textwrap.wrap(part, chars))) for part in str(text or "").split("\n"))


def style(cell, font=FONT, alignment=LEFT, fill=None, border=BORDER):
    cell.font, cell.alignment, cell.border = font, alignment, border
    if fill is not None:
        cell.fill = fill


def merged(ws, top, left, bottom, right, value, font=FONT, alignment=LEFT, fill=None, border=BORDER):
    """Значення в об'єднаних клітинках; оформлення - у кожної клітинки
    діапазону (інакше межа видна лише в першої)."""
    for row in range(top, bottom + 1):
        for col in range(left, right + 1):
            style(ws.cell(row=row, column=col), font, alignment, fill, border)
    cell = ws.cell(row=top, column=left, value=value)
    if (top, left) != (bottom, right):
        ws.merge_cells(start_row=top, start_column=left, end_row=bottom, end_column=right)
    return cell


def write_heading(ws, title, subtitle=None):
    """Заголовок аркуша (рядок 1) і підзаголовок - підсумок одним рядком
    (рядок 2). Повертає перший вільний рядок після порожнього."""
    cell = ws.cell(row=1, column=1, value=title)
    cell.font = TITLE_FONT
    cell.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[1].height = 24
    if subtitle:
        cell = ws.cell(row=2, column=1, value=subtitle)
        cell.font = SUBTITLE_FONT
        cell.alignment = Alignment(horizontal="left", vertical="center")
        return 4
    return 3


def _rich(paragraphs):
    """Абзаци (мітка, текст): мітка ("Що робити.") - жирним."""
    size = FONT.sz
    plain = InlineFont(rFont=FONT_NAME, sz=size)
    bold = InlineFont(rFont=FONT_NAME, sz=size, b=True)
    blocks = []
    for index, (label, text) in enumerate(paragraphs):
        prefix = "\n" if index else ""
        if label:
            blocks.append(TextBlock(bold, f"{prefix}{label} "))
            blocks.append(TextBlock(plain, text))
        else:
            blocks.append(TextBlock(plain, f"{prefix}{text}"))
    return CellRichText(blocks)


def write_note(ws, row, paragraphs, widths):
    """Блок "Що тут / Що робити": абзаци paragraphs ((мітка чи None, текст))
    в одній об'єднаній клітинці на ширину widths (ширини колонок аркуша від
    першої), світло-бірюзова заливка. Висота - під текст (Excel сам не
    підбирає висоту об'єднаних клітинок). Повертає рядок після блоку й
    порожнього рядка."""
    plain = "\n".join(" ".join(part for part in paragraph if part) for paragraph in paragraphs)
    cell = merged(ws, row, 1, row, len(widths), _rich(paragraphs), alignment=TOP_LEFT, fill=NOTE_FILL,
                  border=NO_BORDER)
    cell.border = _NOTE_BORDER
    ws.row_dimensions[row].height = lines_needed(plain, sum(widths)) * LINE_HEIGHT + _NOTE_PADDING
    return row + 2


def write_section(ws, row, title, hint=None, widths=None):
    """Назва розділу і, якщо є, пояснення під нею (курсивом, на ширину
    widths). Повертає рядок, з якого починається таблиця розділу."""
    cell = ws.cell(row=row, column=1, value=title)
    cell.font = SECTION_FONT
    cell.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[row].height = 21
    row += 1
    if hint:
        merged(ws, row, 1, row, len(widths), hint, font=HINT_FONT, alignment=TOP_LEFT, border=NO_BORDER)
        # Курсив 11 пт вужчий за Times New Roman 12, на який розрахована
        # lines_needed (виміряно в Excel: на одиницю ширини - 1,08 літери).
        ws.row_dimensions[row].height = lines_needed(hint, sum(widths) * 1.05) * LINE_HEIGHT * 11 / 12 + 4
        row += 1
    return row


def write_title(ws, row, text, font=SECTION_FONT):
    """Рядок-назва без пояснення; повертає номер наступного рядка."""
    cell = ws.cell(row=row, column=1, value=text)
    cell.font = font
    cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=False)
    return row + 1


def write_header(ws, row, headers, start_col=1):
    for col, header in enumerate(headers, start=start_col):
        style(ws.cell(row=row, column=col, value=header), HEADER_FONT, HEADER_ALIGNMENT, HEADER_FILL)


def write_table(ws, row, headers, rows, fill=None, centered=(), muted=(), bold=()):
    """Таблиця з шапкою headers і рядками rows (списки значень). fill(i, j,
    значення) - заливка клітинки (None - без заливки); centered, muted (сірим
    дрібніше) і bold - номери колонок (з 0). Висоту рядків Excel підбирає сам.
    Повертає номер рядка після таблиці й порожнього рядка."""
    write_header(ws, row, headers)
    for row_index, values in enumerate(rows):
        for col_index, value in enumerate(values):
            font = MUTED_FONT if col_index in muted else BOLD_FONT if col_index in bold else FONT
            chosen = fill(row_index, col_index, value) if fill else None
            style(ws.cell(row=row + 1 + row_index, column=col_index + 1, value=value), font,
                  CENTER if col_index in centered else LEFT, chosen)
    return row + len(rows) + 2


def write_spanned(ws, row, columns, rows, widths, fill=None, muted=(), centered=None, bold=()):
    """Таблиця, де кожна колонка columns ((заголовок, скільки колонок аркуша
    займає)) - об'єднані клітинки: так під таблицею з іншими колонками можна
    покласти ще одну. widths - ширини колонок аркуша (від першої; далі -
    остання). fill(номер колонки, значення) - заливка; muted (сірим
    дрібніше), bold і centered (None - числа по центру) - номери колонок.
    Висоту рядків задаємо самі: об'єднаним клітинкам Excel її не підбирає.
    Повертає номер рядка після таблиці й порожнього рядка."""
    def width_of(first, span):
        return sum(widths[min(col, len(widths)) - 1] for col in range(first, first + span))

    col, lines = 1, 1
    for header, span in columns:
        merged(ws, row, col, row, col + span - 1, header, HEADER_FONT, HEADER_ALIGNMENT, HEADER_FILL)
        lines = max(lines, lines_needed(header, width_of(col, span)))
        col += span
    ws.row_dimensions[row].height = lines * LINE_HEIGHT + _ROW_PADDING
    for offset, values in enumerate(rows, start=1):
        col, lines = 1, 1
        for index, ((_header, span), value) in enumerate(zip(columns, values)):
            chosen = fill(index, value) if fill else None
            is_centered = isinstance(value, int) if centered is None else index in centered
            font = MUTED_FONT if index in muted else BOLD_FONT if index in bold else FONT
            merged(ws, row + offset, col, row + offset, col + span - 1, value, font=font,
                   alignment=CENTER if is_centered else LEFT, fill=chosen)
            lines = max(lines, lines_needed(value, width_of(col, span)))
            col += span
        ws.row_dimensions[row + offset].height = lines * LINE_HEIGHT + _ROW_PADDING
    return row + len(rows) + 2


def set_widths(ws, widths):
    for col, width in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(col)].width = width


def finish_sheet(ws):
    """Без сітки (таблиці мають власні межі) і друк альбомно на ширину
    сторінки."""
    ws.sheet_view.showGridLines = False
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)


def one_day_hint(sheet_title):
    """Кінець абзацу "Що робити" звірок рапортів і відомостей підрозділів:
    вони лише за обрану дату (рішення користувача 25.12.2026), тож вносити
    кожну вже відому розбіжність в "Ігнорування розбіжностей" не треба."""
    return ("Назавтра цих розбіжностей тут уже не буде, тож вносити людей в «Ігнорування розбіжностей» не треба - "
            f"хіба що хибну розбіжність (звірка «{sheet_title}» у НАЛАШТУВАННЯ.xlsx), щоб не бачити її, коли "
            "звіряєте цю ж дату ще раз.")


def people_count(count):
    """"1 людина", "3 людини", "5 людей"."""
    if count % 10 == 1 and count % 100 != 11:
        word = "людина"
    elif count % 10 in (2, 3, 4) and count % 100 not in (12, 13, 14):
        word = "людини"
    else:
        word = "людей"
    return f"{count} {word}"


# ---------------------------------------------------------------- "Зміст" mis_match.xlsx

_CONTENTS_WIDTHS = [5, 30, 62, 62]


def write_contents_sheet(ws, entries, when):
    """Аркуш "Зміст" (content/mismatch_workbook.py): що це за файл і по рядку
    на кожен аркуш звірки - назва посиланням, що перевірено, що робити.
    entries - [(назва аркуша, що перевірено, що робити)], when - коли
    оновлено."""
    row = write_heading(ws, "Що знайшла програма: розбіжності й виплати під питанням",
                        f"Файл mis_match.xlsx · оновлено {when:%d.%m.%Y %H:%M} · аркушів: {len(entries)}")
    row = write_note(ws, row, [
        ("Що це.", "Кожна перевірка програми пише сюди свій аркуш - лише коли знайшла, що виправити. "
                   "Перевірки без розбіжностей тут немає."),
        ("Як читати.", "Натисніть назву аркуша, щоб перейти до нього. Угорі кожного аркуша - що там і що робити."),
    ], _CONTENTS_WIDTHS)
    write_header(ws, row, ["№", "Аркуш", "Що перевірено", "Що робити"])
    for number, (title, checked, todo) in enumerate(entries, start=1):
        line = row + number
        style(ws.cell(row=line, column=1, value=number), alignment=CENTER)
        link = ws.cell(row=line, column=2, value=title)
        style(link, LINK_FONT)
        # Перехід усередині книги (location), а не зовнішнє посилання.
        link.hyperlink = Hyperlink(ref=link.coordinate, location=f"'{title}'!A1", display=title)
        style(ws.cell(row=line, column=3, value=checked))
        style(ws.cell(row=line, column=4, value=todo))
    set_widths(ws, _CONTENTS_WIDTHS)
    finish_sheet(ws)
