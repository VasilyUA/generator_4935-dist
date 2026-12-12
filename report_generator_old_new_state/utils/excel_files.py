"""Пошук книги Excel незалежно від розширення: ту саму книгу зберігають і як
.xlsx, і як .xlsm (з макросами), тож програма приймає обидва."""
import os

EXCEL_EXTENSIONS = (".xlsx", ".xlsm")


def excel_candidates(path):
    """path і той самий файл з іншими розширеннями Excel - у такому порядку."""
    base = os.path.splitext(path)[0]
    return [path] + [base + extension for extension in EXCEL_EXTENSIONS if base + extension != path]


def find_excel_file(path):
    """Перший наявний файл з excel_candidates(path); немає жодного - None."""
    return next((candidate for candidate in excel_candidates(path) if os.path.isfile(candidate)), None)
