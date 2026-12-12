"""Генерує МІНІМАЛЬНИЙ приклад resources/НАЛАШТУВАННЯ.xlsx (вигадані назви) +
resources/СПИСОК.xlsx + resources/ЗАДАЧІ.xlsx + mass_movement.xlsx (у КОРЕНІ
проєкту, не в resources/) - кілька вигаданих рядків, щоб було видно точну
структуру. Книги - .xlsx: openpyxl не пише макросів, а .xlsm без них Excel не
відкриває; програма читає і .xlsx, і .xlsm. Не чіпає файли, які вже існують (з
будь-яким із цих розширень).
Запуск: python resources_example/generate_sample.py (з кореня проєкту)."""
import os
import sys

from openpyxl import Workbook

sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))

from utils import settings_book  # noqa: E402
from utils.excel_files import find_excel_file  # noqa: E402

ROOT_DIR = os.path.join(os.path.dirname(__file__), "..")
RESOURCES_DIR = os.path.join(ROOT_DIR, "resources")
SETTINGS_PATH = os.path.join(RESOURCES_DIR, settings_book.SETTINGS_FILE_NAME)
SPISOK_PATH = os.path.join(RESOURCES_DIR, "СПИСОК.xlsx")
ZADACHI_PATH = os.path.join(RESOURCES_DIR, "ЗАДАЧІ.xlsx")
MASS_MOVEMENT_PATH = os.path.join(ROOT_DIR, "mass_movement.xlsx")

# Вигадані люди для прикладу (№ посади - наскрізний ID, той самий у обох файлах)
# - НІКОЛИ не вставляйте сюди реальні ПІБ.
PEOPLE = [
    # №, підрозділ, ВОС, звання за штатом, звання фактичне, ПІБ (називний)
    (1, "Підрозділ 1", "0000", "солдат", "солдат", "ПЕРШИЙ Перший Першович"),
    (2, "Підрозділ 2", "0000", "майор", "майор", "ДРУГИЙ Другий Другович"),
]


def _col_index(letter):
    idx = 0
    for ch in letter:
        idx = idx * 26 + (ord(ch.upper()) - ord("A") + 1)
    return idx - 1


def _row(width, values_by_letter):
    row = [""] * width
    for letter, value in values_by_letter.items():
        row[_col_index(letter)] = value
    return row


def _write_if_missing(path, build_fn, label=""):
    existing = find_excel_file(path)
    if existing:
        print(f"{existing} вже існує - пропускаю.")
        return
    build_fn()
    print(f"Створено {path}{label}")


def main():
    os.makedirs(RESOURCES_DIR, exist_ok=True)

    if not os.path.exists(SETTINGS_PATH):
        settings_book.write_settings(SETTINGS_PATH, settings_book.default_settings())
        print(f"Створено {SETTINGS_PATH} (впишіть свої військову частину, батальйон і аркуш списку).")
    sheet_name = settings_book.read_settings(SETTINGS_PATH)[0]["unit"]["PERSONEL_LIST_SHEET_NAME"]

    def build_spisok():
        width = _col_index("U") + 1
        wb = Workbook()
        ws = wb.active
        ws.title = sheet_name
        ws.append(_row(width, {
            "N": "підрозділ повністю", "O": "№", "R": "ВОС",
            "S": "звання за штатом", "T": "звання фактичне", "U": "ПІБ",
        }))
        for pos_id, pidrozdil, vos, rank_state, rank_fact, pib in PEOPLE:
            ws.append(_row(width, {
                "N": pidrozdil, "O": pos_id, "R": vos, "S": rank_state, "T": rank_fact, "U": pib,
            }))
        wb.save(SPISOK_PATH)

    def build_zadachi():
        wb = Workbook()
        ws = wb.active
        ws.title = "Аркуш1"
        ws.append([
            "№ посади", "Підрозділ", "Посада називний", "посада називний", "ПІБ називний",
            "Посада родовий", "посада родовий", "ПІБ родовий",
            "Посада давальний", "посада давальний", "ПІБ давальний",
        ])
        for pos_id, pidrozdil, _vos, _rs, _rf, pib in PEOPLE:
            ws.append([pos_id, pidrozdil, "Стрілець", "стрільця", pib, "стрільця", "стрільця", pib, "стрільцю", "стрільцю", pib])
        wb.save(ZADACHI_PATH)

    def build_mass_movement():
        wb = Workbook()
        ws = wb.active
        ws.title = "Аркуш1"
        ws.append([
            "НОМЕР ПОСАДИ З ЯКОЇ ПЕРЕМІЩУЄТЬСЯ ОСОБА",
            "НОМЕР ПОСАДИ НА ЯКУ ПЕРЕМІЩУЄТЬСЯ ОСОБА",
            "КОМАНДИР ВЗВОДУ ЧИ РОТИ АБО ЇХ ТВО ЯКІ КЛОПОЧУТЬ КОМАНДИРУ БАТАЛЬЙОНУ",
            "КОМАНДИР БАТАЛЬЙОНУ АБО ЙОГО ТВО",
        ])
        ws.append([1, 2, 1, 2])  # приклад: переміщення з посади 1 на посаду 2
        wb.save(MASS_MOVEMENT_PATH)

    _write_if_missing(SPISOK_PATH, build_spisok, f" (аркуш '{sheet_name}').")
    _write_if_missing(ZADACHI_PATH, build_zadachi)
    _write_if_missing(MASS_MOVEMENT_PATH, build_mass_movement, " (лише для 'Рапорти на масове переміщення').")
    print("Замініть вигаданих людей на реальних.")


if __name__ == "__main__":
    main()
