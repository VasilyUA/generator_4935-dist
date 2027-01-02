"""Аркуш "Розрахунок" в ОБЛІК для виплат (прохання користувача 29.12.2026):
вписуєш суму, ставиш прапорці біля людей - сума ділиться між позначеними
пропорційно їхнім дням зі "100" за період. Усе рахують формули Excel з аркуша
табеля, тож виправлене в табелі одразу видно тут. Суму й людей, позначених
наперед, задають у НАЛАШТУВАННЯ.xlsx.

Прапорці в клітинках є в Excel 365; openpyxl їх не пише, тому
enable_checkboxes дописує їх у вже збережений файл."""

import os
import posixpath
import re
import zipfile
from xml.etree import ElementTree

from openpyxl.styles import Alignment, Border, Font, PatternFill, Protection, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

from constants import PIB_COLUMN_NAME
from content.oblik_timesheet import normalize_name

SHEET_TITLE = "Розрахунок"
CATEGORY = 100  # дні з якою категорією рахуються
HEADERS = ("Обрати", "Прізвище (пошук)", "ПІБ", "Початок періоду", "Кінець періоду", "Днів зі «100»", "Частка",
           "До сплати, грн")
_WIDTHS = (9, 28, 44, 17, 17, 16, 11, 18)
HEADER_ROW = 9
_SUM_CELL, _FIRST_CELL, _LAST_CELL = "$C$2", "$C$3", "$C$4"

_HEADER_FILL = PatternFill("solid", fgColor="FF1F3864")
_INPUT_FILL = PatternFill("solid", fgColor="FFFFF2CC")
_LINE = Side(style="thin", color="FFD9D9D9")
_BORDER = Border(left=_LINE, right=_LINE, top=_LINE, bottom=_LINE)
_CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
_DATE, _MONEY = "DD.MM.YYYY", "#,##0.00"


def add_calculation_sheet(timesheet, total=None, default_names=()):
    """Додає (чи будує заново) аркуш SHEET_TITLE у книзі timesheet. Викликати
    після всіх змін колонок табеля. total - сума в клітинці "Сума" (None -
    порожньо), default_names - ПІБ, позначені наперед: вони стоять угорі списку
    в тому самому порядку, далі - решта в порядку табеля. Повертає ті з
    default_names, яких у табелі немає."""
    wb, source = timesheet.wb, timesheet.ws
    if SHEET_TITLE in wb.sheetnames:
        del wb[SHEET_TITLE]
    ws = wb.create_sheet(SHEET_TITLE)

    pib_col = timesheet.label_columns[PIB_COLUMN_NAME]
    rows = timesheet.person_rows()
    wanted = dict.fromkeys(normalize_name(name) for name in default_names)
    chosen = [name for name in wanted if name in rows]
    others = sorted((name for name in rows if name not in wanted), key=rows.get)
    pibs = [source.cell(row=rows[name], column=pib_col).value for name in chosen + others]
    first_row = HEADER_ROW + 1
    last_row = HEADER_ROW + max(len(pibs), 1)

    days = [day for _col, day in timesheet.date_columns]
    columns = [col for col, _day in timesheet.date_columns]
    left, right = get_column_letter(min(columns)), get_column_letter(max(columns))
    pib_letter = get_column_letter(pib_col)
    table = "'" + source.title.replace("'", "''") + "'!"
    bottom = max(source.max_row, 2)
    header_range = f"{table}${left}$1:${right}$1"
    body_range = f"{table}${left}$2:${right}${bottom}"
    names_range = f"{table}${pib_letter}$2:${pib_letter}${bottom}"

    ws["A1"] = f"Розрахунок суми за днями зі «{CATEGORY}»"
    ws["A1"].font = Font(bold=True, size=14)
    ticked = f"$A${first_row}:$A${last_row}"
    totals = (
        (2, "Сума, грн", None, _MONEY),
        (3, "Початок періоду", min(days), _DATE),
        (4, "Кінець періоду", max(days), _DATE),
        (5, "Обрано людей", f"=COUNTIF({ticked},TRUE)", "0"),
        (6, f"Днів зі «{CATEGORY}» в обраних", f"=SUMIF({ticked},TRUE,$F${first_row}:$F${last_row})", "0"),
        (7, "Розподілено, грн", f"=SUM($H${first_row}:$H${last_row})", _MONEY),
    )
    for row, name, value, number_format in totals:
        ws.cell(row=row, column=2, value=name).font = Font(bold=True)
        cell = ws.cell(row=row, column=3, value=value)
        cell.number_format, cell.border = number_format, _BORDER
        cell.alignment = Alignment(horizontal="right")
        if row <= 4:
            cell.fill = _INPUT_FILL
    amount = DataValidation(type="decimal", operator="greaterThanOrEqual", formula1="0", allow_blank=True)
    amount.error = "Впишіть суму числом."
    ws.add_data_validation(amount)
    amount.add("C2")
    ws["C2"].value = total

    for col, (title, width) in enumerate(zip(HEADERS, _WIDTHS), start=1):
        cell = ws.cell(row=HEADER_ROW, column=col, value=title)
        cell.fill, cell.alignment, cell.border = _HEADER_FILL, _CENTER, _BORDER
        cell.font = Font(bold=True, color="FFFFFFFF")
        ws.column_dimensions[get_column_letter(col)].width = width
    ws.row_dimensions[HEADER_ROW].height = 30

    for row, pib in enumerate(pibs, start=first_row):
        # Заокруглення наростаючим підсумком: разом виходить рівно вписана сума,
        # без загублених копійок.
        so_far = f"SUMIF($A${first_row}:$A{row},TRUE,$F${first_row}:$F{row})"
        share = (f'=IF(G{row}="","",ROUND({_SUM_CELL}*{so_far}/$C$6,2)'
                 f"-ROUND({_SUM_CELL}*({so_far}-F{row})/$C$6,2))")
        name = str(pib).split()[0].capitalize()
        counted = (f"=IFERROR(COUNTIFS(INDEX({body_range},MATCH($C{row},{names_range},0),0),{CATEGORY},"
                   f'{header_range},">="&$D{row},{header_range},"<="&$E{row}),0)')
        values = (
            (row - first_row < len(chosen), "General"), (name, "General"), (pib, "General"), (f"={_FIRST_CELL}", _DATE),
            (f"={_LAST_CELL}", _DATE), (counted, "0"),
            (f'=IF(AND($A{row}=TRUE,$C$6>0),F{row}/$C$6,"")', "0.0%"),
            (share, _MONEY),
        )
        for col, (value, number_format) in enumerate(values, start=1):
            cell = ws.cell(row=row, column=col, value=value)
            cell.number_format, cell.border = number_format, _BORDER
        # Власний вигляд клітинки прапорця: за ним enable_checkboxes і впізнає її.
        box = ws.cell(row=row, column=1)
        box.alignment, box.protection = _CENTER, Protection(locked=False)

    ws.freeze_panes = f"A{first_row}"
    ws.auto_filter.ref = f"A{HEADER_ROW}:{get_column_letter(len(HEADERS))}{last_row}"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    return list(dict.fromkeys(name for name in default_names if normalize_name(name) not in rows))


# ---------------------------------------------------------------- прапорці

_PART = "xl/featurePropertyBag/featurePropertyBag.xml"
_PART_XML = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    '<FeaturePropertyBags xmlns="http://schemas.microsoft.com/office/spreadsheetml/2022/featurepropertybag">'
    '<bag type="Checkbox"/><bag type="XFControls"><bagId k="CellControl">0</bagId></bag>'
    '<bag type="XFComplement"><bagId k="XFControls">1</bagId></bag>'
    '<bag type="XFComplements" extRef="XFComplementsMapperExtRef"><a k="MappedFeaturePropertyBags">'
    "<bagId>2</bagId></a></bag></FeaturePropertyBags>"
)
_CONTENT_TYPE = f'<Override PartName="/{_PART}" ContentType="application/vnd.ms-excel.featurepropertybag+xml"/>'
_RELATION = ('<Relationship Id="rIdCheckbox" '
             'Type="http://schemas.microsoft.com/office/2022/11/relationships/FeaturePropertyBag" '
             'Target="featurePropertyBag/featurePropertyBag.xml"/>')
_EXTENSION = ('<extLst><ext uri="{C7286773-470A-42A8-94C5-96B5CB345126}" '
              'xmlns:xfpb="http://schemas.microsoft.com/office/spreadsheetml/2022/featurepropertybag">'
              '<xfpb:xfComplement i="0"/></ext></extLst>')
_MAIN = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
_REL_ID = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"


def _sheet_part(book, title):
    relations = ElementTree.fromstring(book.read("xl/_rels/workbook.xml.rels"))
    targets = {item.get("Id"): item.get("Target") for item in relations}
    for sheet in ElementTree.fromstring(book.read("xl/workbook.xml")).iter(f"{_MAIN}sheet"):
        if sheet.get("name") == title:
            target = targets[sheet.get(_REL_ID)]
            return target.lstrip("/") if target.startswith("/") else posixpath.join("xl", target)
    return None


def _with_checkbox_styles(styles, indexes):
    """styles.xml, де cellXfs з номерами indexes - прапорці."""
    block = re.search(r"<cellXfs[^>]*>(.*?)</cellXfs>", styles, re.S)
    formats = re.findall(r"<xf\b[^>]*?/>|<xf\b[^>]*?>.*?</xf>", block.group(1), re.S)
    for index in indexes:
        text = formats[index]
        formats[index] = (f"{text[:-2]}>{_EXTENSION}</xf>" if text.endswith("/>")
                          else text[:-len("</xf>")] + _EXTENSION + "</xf>")
    return styles[:block.start(1)] + "".join(formats) + styles[block.end(1):]


def enable_checkboxes(path, title=SHEET_TITLE):
    """Клітинки ІСТИНА/ХИБНІСТЬ колонки A аркуша title стають прапорцями."""
    temporary = f"{path}.tmp"
    with zipfile.ZipFile(path) as book:
        part = _sheet_part(book, title)
        if part is None or _PART in book.namelist():
            return
        indexes = sorted({
            int(cell.get("s", 0)) for cell in ElementTree.fromstring(book.read(part)).iter(f"{_MAIN}c")
            if cell.get("t") == "b" and re.fullmatch(r"A\d+", cell.get("r", ""))
        })
        if not indexes:
            return
        edits = {
            "[Content_Types].xml": lambda text: text.replace("</Types>", _CONTENT_TYPE + "</Types>"),
            "xl/_rels/workbook.xml.rels": lambda text: text.replace("</Relationships>", _RELATION + "</Relationships>"),
            "xl/styles.xml": lambda text: _with_checkbox_styles(text, indexes),
        }
        with zipfile.ZipFile(temporary, "w", zipfile.ZIP_DEFLATED) as result:
            for item in book.infolist():
                data = book.read(item.filename)
                if item.filename in edits:
                    data = edits[item.filename](data.decode("utf-8")).encode("utf-8")
                result.writestr(item, data)
            result.writestr(_PART, _PART_XML)
    os.replace(temporary, path)
