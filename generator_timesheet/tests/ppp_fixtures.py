"""Синтетична книга ОБЛІК ППП (resources/addons) для тестів: аркуші, рядок
назви, заголовки в рядку 2 (ПІБ у різних аркушах - у різних колонках) і,
за потреби, порожні рядки з оформленням після даних - як у реальній книзі."""

from openpyxl import Workbook
from openpyxl.styles import Border, Side

PIB_HEADER = "Прізвище, ім'я, по батькові військовослужбовця"

# Аркуш -> (рядок назви, заголовки, {ключ: колонка}) - як у реальній книзі.
SHEETS = {
    "СЗЧ": (
        "Інформація про в/с які самовільно залишили військову службу",
        ["№", PIB_HEADER, "Звання ", "Вхідний номер рапорта про самовільне залишення військової частини",
         "Дата, номер наказу про призначення розслідування",
         "Дата подання рапорта/доповіді про факт повернення в/с до військової частини",
         "Дата, номер наказу про результати розслідування"],
        {"number": 1, "pib": 2, "rank": 3, "report": 4, "order": 5, "return": 6, "result": 7},
    ),
    "ТРАМИ-ПОРАНЕННЯ": (
        "Інформація про в/с які отримали травми/поранення",
        ["№", "Звання", PIB_HEADER, "Вхідний номер рапорта та доповіді про травмування, дата подання",
         "Інформація про подію ", "Дата, номер наказу про призначення розслідування",
         "Дата, номер наказу про результати розслідування"],
        {"number": 1, "rank": 2, "pib": 3, "report": 4, "info": 5, "order": 6, "result": 7},
    ),
    "СТЯГНЕНЯ": (
        "Інформація про в/с яких привели до дисциплінарної відповідальності",
        ["Стовпець1", "№", "Звання", PIB_HEADER, "Вхідний номер рапорта про дисциплінарне покарання",
         "Дата, номер наказу про дисциплінарне покарання", "Покарання"],
        {"number": 2, "rank": 3, "pib": 4, "report": 5, "order": 6, "punishment": 7},
    ),
    "ЗНИКЛІ БЕЗВІСТІ": (
        "Інформація про в/с як зниклі безвісті ",
        ["№ п\\п", PIB_HEADER, "Звання", "Вхідний номер рапорта ", "Повернення",
         "Дата, номер наказу про призначення розслідування", "Дата, номер наказу про результати розслідування"],
        {"number": 1, "pib": 2, "rank": 3, "report": 4, "return": 5, "order": 6, "result": 7},
    ),
    "РІЗНЕ": (
        "РІЗНЕ",
        ["№п/п", PIB_HEADER, "Звання", "Вхідний номер рапорта та дата",
         "Дата і номер наказу про призначення розслідування", "Наказ завершення"],
        {"number": 1, "pib": 2, "rank": 3, "report": 4, "order": 5, "result": 6},
    ),
}

_THIN = Side(style="thin")


def write_ppp_book(path, rows_by_sheet=None, without=(), styled_empty_rows=0, rows_after_gap=None):
    """Книга з усіма аркушами SHEETS, крім without. rows_by_sheet: {аркуш:
    [{ключ колонки ("pib", "report", "order", "return", "info", "punishment",
    "result"): значення}, ...]}; "№" і звання заповнюються самі.
    styled_empty_rows - стільки порожніх рядків з рамками після даних кожного
    аркуша (у реальній книзі - мільйони), а rows_after_gap ({аркуш: [рядок]})
    - рядки вже після них."""
    wb = Workbook()
    wb.remove(wb.worksheets[0])
    for sheet_name, (title, headers, columns) in SHEETS.items():
        if sheet_name in without:
            continue
        ws = wb.create_sheet(sheet_name)
        ws.cell(row=1, column=1, value=title)
        for column, header in enumerate(headers, start=1):
            ws.cell(row=2, column=column, value=header)
        row = 3
        rows = list((rows_by_sheet or {}).get(sheet_name, ()))
        for number, values in enumerate(rows, start=1):
            _write_row(ws, row, columns, number, values)
            row += 1
        for _ in range(styled_empty_rows):
            for column in range(1, len(headers) + 1):
                ws.cell(row=row, column=column).border = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
            row += 1
        for number, values in enumerate((rows_after_gap or {}).get(sheet_name, ()), start=len(rows) + 1):
            _write_row(ws, row, columns, number, values)
            row += 1
    wb.save(str(path))
    return str(path)


def _write_row(ws, row, columns, number, values):
    ws.cell(row=row, column=columns["number"], value=str(number))
    ws.cell(row=row, column=columns["rank"], value="матрос")
    for key, value in values.items():
        ws.cell(row=row, column=columns[key], value=value)
