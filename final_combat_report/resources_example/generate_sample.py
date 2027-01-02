"""Генерує МІНІМАЛЬНИЙ приклад resources/СПИСОК.xlsx (кілька вигаданих
рядків, щоб було видно точну структуру) і книгу налаштувань
resources/НАЛАШТУВАННЯ.xlsx з вигаданими назвами бригади, батальйону й
підрозділів - не чіпає файли, які вже існують.
Запуск: python resources_example/generate_sample.py (з кореня проєкту).

Щоденний вміст звіту (КСП, положення військ, проблемні питання) - аркуші тієї
ж книги налаштувань, вони заповнюються вручну."""
import os
import sys

from openpyxl import Workbook

sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))

from utils import settings_book  # noqa: E402

RESOURCES_DIR = os.path.join(os.path.dirname(__file__), "..", "resources")
OUT_PATH = os.path.join(RESOURCES_DIR, "СПИСОК.xlsx")
SETTINGS_PATH = os.path.join(RESOURCES_DIR, settings_book.SETTINGS_FILE_NAME)

# Вигадані люди для прикладу - НІКОЛИ не вставляйте сюди реальні ПІБ/позивні.
# Колонки, які реально читає код: P (ПІБ), AA (позивний), K (посада),
# N (звання за штатом), O (звання фактичне) - решта літер лишаються порожніми.
# Двоє останніх - на посадах "Командир батальйону"/"Начальник штабу-заступник
# командира батальйону" (constants.COMMANDER_POSADA/CHIEF_OF_STAFF_POSADA,
# фіксований текст) - без них підпис наприкінці звіту не сформується.
PEOPLE = [
    ("ПЕРШИЙ Перший Першович", "Сокіл", "Стрілець", "солдат", "солдат"),
    ("ДРУГИЙ Другий Другович", "Беркут", "Командир батальйону", "майор", "майор"),
    ("ТРЕТІЙ Третій Третьович", "Гриф", "Начальник штабу-заступник командира батальйону", "капітан", "капітан"),
]


def _col_index(letter):
    idx = 0
    for ch in letter:
        idx = idx * 26 + (ord(ch.upper()) - ord("A") + 1)
    return idx - 1


def main():
    os.makedirs(RESOURCES_DIR, exist_ok=True)

    if not os.path.exists(SETTINGS_PATH):
        settings_book.write_settings(SETTINGS_PATH, settings_book.default_settings())
        print(f"Створено {SETTINGS_PATH} (впишіть свої бригаду, батальйон і підрозділи).")
    settings, _ = settings_book.read_settings(SETTINGS_PATH)
    sheet_name = settings["unit"]["PERSONEL_LIST_SHEET_NAME"]

    if os.path.exists(OUT_PATH):
        print(f"{OUT_PATH} вже існує - нічого не роблю (заберіть/перейменуйте файл, якщо хочете новий приклад).")
        return

    width = _col_index("AA") + 1
    wb = Workbook()
    ws = wb.active
    ws.title = sheet_name

    header = [""] * width
    header[_col_index("P")] = "ПІБ"
    header[_col_index("K")] = "Посада"
    header[_col_index("N")] = "звання за штатом"
    header[_col_index("O")] = "звання фактичне"
    header[_col_index("AA")] = "позивний"
    ws.append(header)

    for pib, callsign, posada, rank_state, rank_fact in PEOPLE:
        row = [""] * width
        row[_col_index("P")] = pib
        row[_col_index("K")] = posada
        row[_col_index("N")] = rank_state
        row[_col_index("O")] = rank_fact
        row[_col_index("AA")] = callsign
        ws.append(row)

    os.makedirs(RESOURCES_DIR, exist_ok=True)
    wb.save(OUT_PATH)
    print(f"Створено {OUT_PATH}")
    print("Замініть вигаданих людей на реальних.")


if __name__ == "__main__":
    main()
