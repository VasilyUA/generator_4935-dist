"""Колонка ОБЛІК.xlsx, яку програма заповнює сама (рішення користувача):
TASK_COLUMN_NAME ("Завдання яке виконує військовослужбовець подають в БЧС")
одразу після ПІБ - завдання людини з БЧС групи Signal (колонка "Бойове
завдання яке виконує військовослужбовець" аркуша БЧС). Колонки немає -
вставляється, є - оновлюються її клітинки: людина є у БЧС - клітинка така
сама, як у БЧС (порожнє там - порожньо й тут); людини в БЧС немає - клітинка
не змінюється. Людей підрозділів, які БЧС не подають (штаб, управління ... -
таблиця "Кому ставиться завдання" книги налаштувань), запис не чіпає: їхні
завдання вписують у ОБЛІК.xlsx вручну, за посадою.

Запис - utils/xlsx_patch.py: змінюється лише XML аркуша, решта книги
(формули, фільтри, надбудови) лишається як була."""
import math
from dataclasses import dataclass, field

from openpyxl.utils import get_column_letter

from content.entry_exit import pib_key
from utils.column_names import TASK_COLUMN_NAME, canonical_column_name
from utils.xlsx_patch import XlsxBook, XlsxPatchError

PIB_HEADER = "ПІБ"
_HEADER_ROW = 1
_TASK_WIDTH = 40


@dataclass
class ColumnUpdate:
    """Що змінено в колонці одного аркуша."""
    sheet: str
    column: int = 0
    created: bool = False
    # Колонку не вдалось вставити після ПІБ (reason - чому) - її дописано в кінець.
    at_end: bool = False
    reason: str = ""
    changed: dict = field(default_factory=dict)  # {pib_key(ПІБ): нове значення}

    @property
    def letter(self):
        return get_column_letter(self.column)


def _one_line(value):
    if value is None or (isinstance(value, float) and math.isnan(value)):
        return ""
    return " ".join(str(value).split())


def _find_header(sheet, name):
    wanted = canonical_column_name(name)
    return next((column for column, text in sheet.row_texts(_HEADER_ROW).items()
                 if canonical_column_name(text) == wanted), None)


def _people(sheet, pib_column):
    """[(рядок, pib_key(ПІБ))] рядків аркуша з ПІБ."""
    return [(row, key) for row, text in sheet.column_texts(pib_column, _HEADER_ROW + 1).items() if (key := pib_key(text))]


def _add_column(sheet, pib_column, header, width, after_pib):
    """Нова колонка header: одразу після ПІБ (after_pib) чи в кінці аркуша.
    Заголовок і клітинки - зі стилем колонки ПІБ."""
    update = ColumnUpdate(sheet.name, created=True)
    column = None
    if after_pib:
        # Перевірка - до будь-яких змін: вставка, що впала б посередині, лишила б
        # аркуш наполовину зсунутим.
        try:
            sheet.book.check_column_insert_supported(sheet.name)
        except XlsxPatchError as error:
            update.reason = str(error)
        else:
            sheet.insert_column(pib_column + 1)
            column = pib_column + 1
    if column is None:
        column = sheet.last_used_column() + 1
        update.at_end = after_pib
        sheet.include_column(column)
    sheet.set_column_width(column, width)
    sheet.set_text(_HEADER_ROW, column, header, style=sheet.style(_HEADER_ROW, pib_column))
    sheet.copy_column_styles(pib_column, column, first_row=_HEADER_ROW + 1)
    update.column = column
    return update


def write_tasks(path, sheet_names, tasks, skip=frozenset()):
    """Завдання tasks ({pib_key(ПІБ): завдання; "" - у БЧС порожньо}) - у колонку
    TASK_COLUMN_NAME аркушів sheet_names книги path; людей skip ({pib_key})
    не чіпає. Колонки немає і жодного завдання - аркуш не змінюється. Повертає
    [ColumnUpdate] (аркуші без ПІБ пропускаються; changed - нові значення, ""
    - клітинку очищено). Нічого не змінилось - файл не перезаписується."""
    tasks = {key: _one_line(value) for key, value in tasks.items() if key not in skip}
    if not any(tasks.values()):
        return []
    book = XlsxBook(path)
    updates = []
    for sheet_name in sheet_names:
        if sheet_name not in book.sheet_names:
            continue
        sheet = book.sheet(sheet_name)
        pib_column = _find_header(sheet, PIB_HEADER)
        if pib_column is None:
            continue
        people = _people(sheet, pib_column)
        column = _find_header(sheet, TASK_COLUMN_NAME)
        if column is None:
            if not any(tasks.get(key) for _row, key in people):
                continue  # у цьому аркуші ні в кого немає завдання - колонка не потрібна
            update = _add_column(sheet, pib_column, TASK_COLUMN_NAME, _TASK_WIDTH, after_pib=True)
        else:
            update = ColumnUpdate(sheet_name, column)
        for row, key in people:
            task = tasks.get(key)
            if task is None or sheet.has_formula(row, update.column) or _one_line(sheet.text(row, update.column)) == task:
                continue
            sheet.set_text(row, update.column, task, style=sheet.style(row, pib_column))
            update.changed[key] = task
        updates.append(update)
    book.save()
    return updates


# ---------------------------------------------------------------- рядки в пам'яті


def _key_of(row, column_name):
    wanted = canonical_column_name(column_name)
    return next((key for key in row if isinstance(key, str) and canonical_column_name(key) == wanted), None)


def row_task(row):
    """Завдання з колонки TASK_COLUMN_NAME рядка ОБЛІК.xlsx чи None."""
    key = _key_of(row, TASK_COLUMN_NAME)
    return (_one_line(row.get(key)) or None) if key is not None else None


def set_row_value(row, column_name, value):
    """value в рядок під ключем колонки column_name (написання як у файлі, якщо
    колонку вже прочитано) - щоб рядки в пам'яті збігались із записаним у файл."""
    row[_key_of(row, column_name) or column_name] = value


def tasks_by_pib(rows):
    """{pib_key(ПІБ): завдання} з колонки TASK_COLUMN_NAME рядків ОБЛІК.xlsx."""
    return {key: task for row in rows if (key := pib_key(row.get("ПІБ"))) and (task := row_task(row))}

