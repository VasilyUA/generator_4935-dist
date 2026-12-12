"""Створює resources/НАЛАШТУВАННЯ.xlsx для макросів Word/Excel з теки
macros_to_word - з ВИГАДАНИМИ значеннями (впишіть свої). Книги, яка вже є, не
чіпає. Макроси читають аркуш «Загальні»: значення - з колонки «Значення» за
ключем у колонці «Параметр» (модуль Налаштування.bas).
Запуск: python resources_example/generate_sample.py (з теки macros_to_word)."""
import os

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill

MACROS_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "..")
SETTINGS_PATH = os.path.join(MACROS_DIR, "resources", "НАЛАШТУВАННЯ.xlsx")

SHEET_NAME = "Загальні"
HEADERS = ("Назва", "Значення", "Пояснення", "Параметр")
HEADER_ROW = 3

# (Параметр, Назва, Пояснення, вигадане значення). Назви підрозділів, посади й
# ПІБ пишуться лише в книзі - у макросах їх немає.
PARAMETERS = (
    ("SUBDIVISIONS", "Підрозділи",
     "Як пишуться в БР одразу після «Командиру», через кому. BoldAfterKomandyru робить їх жирними; "
     "МаскуватиКоординати починає витяг з першого абзацу, де є така назва.",
     "альфа, бета, гама"),
    ("BR_TITLE_BATTALION", "Батальйон у заголовку БР",
     "Як у заголовку «БОЙОВЕ РОЗПОРЯДЖЕННЯ КОМАНДИРА <...> №»: витяг заміняє його на «ВИТЯГ З БОЙОВОГО "
     "РОЗПОРЯДЖЕННЯ КОМАНДИРА <...> №».",
     "0 БАТ"),
    ("COMMANDER_NAME", "Командир: Ім'я ПРІЗВИЩЕ під БР",
     "Після підпису командира витяг вставляє «Згідно з оригіналом:» начальника штабу.",
     "Перший ПЕРШИЙ"),
    ("ACTING_COMMANDER_POSITION", "ТВО командира: рядок посади під БР",
     "Коли БР підписує начальник штабу як ТВО командира, «Згідно з оригіналом:» засвідчує ТВО начальника штабу.",
     "ТВО командира 0 бат 00 обр"),
    ("CHIEF_OF_STAFF_POSITION", "Начальник штабу: посада", "Рядок посади в блоці «Згідно з оригіналом:».",
     "Начальник штабу – заступник командира 0 бат 00 обр"),
    ("CHIEF_OF_STAFF_RANK", "Начальник штабу: звання", "", "майор"),
    ("CHIEF_OF_STAFF_NAME", "Начальник штабу: Ім'я ПРІЗВИЩЕ", "", "Другий ДРУГИЙ"),
    ("ACTING_CHIEF_OF_STAFF_POSITION", "ТВО начальника штабу: посада",
     "Рядок посади в блоці «Згідно з оригіналом:», коли БР підписано ТВО командира.",
     "ТВО начальника штабу – заступника командира 0 бат 00 обр"),
    ("ACTING_CHIEF_OF_STAFF_RANK", "ТВО начальника штабу: звання", "", "капітан"),
    ("ACTING_CHIEF_OF_STAFF_NAME", "ТВО начальника штабу: Ім'я ПРІЗВИЩЕ", "", "Третій ТРЕТІЙ"),
    ("UNIT_SHORT_NAME", "Батальйон і бригада (скорочено)",
     "У заголовку «Бойовий та чисельний склад <...> станом на ...» (макрос Excel Create_Battle_Table_Human).",
     "0 бат 00 обр"),
    ("PERSONNEL_SHEET_NAME", "Аркуш зі списком підрозділів",
     "Аркуш книги БЧС, з колонки H якого Create_Battle_Table_Human бере підрозділи.",
     "00 обр"),
    ("BATTALION_TOTAL_LABEL", "Рядок «Всього» в БЧС 2", "Перший рядок таблиці БЧС 2.", "Всього за 0 батальйон"),
)


def sample_values():
    """{Параметр: вигадане значення}."""
    return {key: value for key, _label, _note, value in PARAMETERS}


def write_settings(path, values):
    """Книга налаштувань макросів зі значеннями values ({Параметр: значення})."""
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = SHEET_NAME
    sheet["A1"] = "Налаштування макросів (macros_to_word). Змінюйте лише колонку «Значення»."
    sheet["A1"].font = Font(bold=True, size=12)
    for column, header in enumerate(HEADERS, start=1):
        cell = sheet.cell(row=HEADER_ROW, column=column, value=header)
        cell.font = Font(bold=True)
        cell.fill = PatternFill("solid", fgColor="D9E1F2")
    for row, (key, label, note, _sample) in enumerate(PARAMETERS, start=HEADER_ROW + 1):
        sheet.cell(row=row, column=1, value=label)
        value = sheet.cell(row=row, column=2, value=values.get(key, ""))
        value.number_format = "@"
        sheet.cell(row=row, column=3, value=note).font = Font(italic=True, color="595959")
        sheet.cell(row=row, column=4, value=key).font = Font(color="808080")
        for column in range(1, 5):
            sheet.cell(row=row, column=column).alignment = Alignment(wrap_text=True, vertical="top")
    for letter, width in zip("ABCD", (36, 55, 70, 32)):
        sheet.column_dimensions[letter].width = width
    sheet.freeze_panes = sheet.cell(row=HEADER_ROW + 1, column=1)
    os.makedirs(os.path.dirname(path), exist_ok=True)
    workbook.save(path)


def main():
    if os.path.exists(SETTINGS_PATH):
        print(f"{SETTINGS_PATH} вже існує - пропускаю.")
        return
    write_settings(SETTINGS_PATH, sample_values())
    print(f"Створено {SETTINGS_PATH} (вигадані значення - впишіть свої).")


if __name__ == "__main__":
    main()
