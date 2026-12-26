import sys
import warnings

import pandas as pd

from helpers import (
    create_or_clear_output_directory,
    excel_col_to_index,
    get_rows,
    input_date,
    print_red,
)
from constants import (
    OUTPUT_DIR,
    PERSONEL_LIST_FILE_NAME_OLD, PERSONEL_LIST_FILE_NAME_NEW, PERSONEL_LIST_SHEET_NAME,
    PERSONEL_LIST_COLUMNS_LETTERS_OLD, PERSONEL_LIST_COLUMNS_LETTERS_NEW,
    TRANSFER_LIST_FILE_NAME, TRANSFER_LIST_SHEET_NAME, TRANSFER_LIST_FILE_COLUMNS_LETTERS,
    TASK_LIST_FILE_NAME, TASK_LIST_SHEET_NAME, TASK_LIST_FILE_COLUMNS_LETTERS,
    TVO_LIST_SHEET_NAME, TVO_LIST_COLUMNS_LETTERS,
)
from generate import generate
from utils.excel_files import excel_candidates, find_excel_file

warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")
warnings.filterwarnings("ignore", category=FutureWarning)


def read_rows(path, sheet_name, column_letters):
    """Рядки аркуша sheet_name книги path (.xlsx чи .xlsm) - лише колонки
    column_letters. Книги немає - червоне повідомлення й вихід."""
    found = find_excel_file(path)
    if found is None:
        print_red(f"Немає файлу {' чи '.join(excel_candidates(path))}. Покладіть його туди й запустіть ще раз.")
        sys.exit(1)
    data = pd.read_excel(found, sheet_name=sheet_name)
    column_names = [data.columns[excel_col_to_index(letter)] for letter in column_letters]
    return get_rows(data, column_names)


def main():
    d = input_date()

    create_or_clear_output_directory(OUTPUT_DIR)

    print("Read personel data old!")
    rows_personel_old = read_rows(PERSONEL_LIST_FILE_NAME_OLD, PERSONEL_LIST_SHEET_NAME, PERSONEL_LIST_COLUMNS_LETTERS_OLD)
    print("Read personel data new!")
    rows_personel_new = read_rows(PERSONEL_LIST_FILE_NAME_NEW, PERSONEL_LIST_SHEET_NAME, PERSONEL_LIST_COLUMNS_LETTERS_NEW)
    print("Read transfer new!")
    rows_move = read_rows(TRANSFER_LIST_FILE_NAME, TRANSFER_LIST_SHEET_NAME, TRANSFER_LIST_FILE_COLUMNS_LETTERS)
    print("Read task data!")
    rows_task = read_rows(TASK_LIST_FILE_NAME, TASK_LIST_SHEET_NAME, TASK_LIST_FILE_COLUMNS_LETTERS)
    print("Read TVO data!")
    rows_tvo = read_rows(TASK_LIST_FILE_NAME, TVO_LIST_SHEET_NAME, TVO_LIST_COLUMNS_LETTERS)

    generate(rows_move, rows_task, rows_personel_old, rows_personel_new, rows_tvo, d)


if __name__ == "__main__":
    main()
