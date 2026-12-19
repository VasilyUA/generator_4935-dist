import os
import sys

from colorama import Fore, Style

from utils import settings_book

_PROJECT_DIR = os.path.dirname(os.path.abspath(__file__))
_RESOURCES_DIR = os.path.join(_PROJECT_DIR, "resources")

# Вхідні книги Excel. Кожну можна зберегти і як .xlsx, і як .xlsm - програма
# шукає обидва розширення (utils/excel_files.py), тут - звичне.
PERSONEL_LIST_FILE_NAME_OLD = os.path.join(_RESOURCES_DIR, "СТАРИЙ_СПИСОК.xlsm")
PERSONEL_LIST_FILE_NAME_NEW = os.path.join(_RESOURCES_DIR, "НОВИЙ_СПИСОК.xlsm")
TASK_LIST_FILE_NAME = os.path.join(_RESOURCES_DIR, "ЗАДАЧІ.xlsm")
TRANSFER_LIST_FILE_NAME = os.path.join(_PROJECT_DIR, "mass_movement.xlsx")  # у корені проєкту, не в resources/

# Книга налаштувань resources/НАЛАШТУВАННЯ.xlsx (utils/settings_book.py) -
# єдине місце назв військової частини й батальйону: у шаблонах рапортів вони
# не пишуться. Немає книги - програма створює її з data.json попередньої версії.
SETTINGS_FILE_NAME = os.path.join(_RESOURCES_DIR, settings_book.SETTINGS_FILE_NAME)
LEGACY_DATA_FILE_NAME = os.path.join(_RESOURCES_DIR, settings_book.LEGACY_DATA_FILE_NAME)


def _load_settings():
    try:
        settings, message = settings_book.load_settings(SETTINGS_FILE_NAME, LEGACY_DATA_FILE_NAME)
    except settings_book.SettingsError as e:
        print(Fore.RED + str(e) + Style.RESET_ALL)
        sys.exit(1)
    if message:
        print(Fore.YELLOW + message + Style.RESET_ALL)
    return settings


_unit = _load_settings()["unit"]
PERSONEL_LIST_SHEET_NAME = _unit["PERSONEL_LIST_SHEET_NAME"]
FULL_MILITARY_UNIT = _unit["FULL_MILITARY_UNIT"]
BATTALION_GENITIVE = _unit["BATTALION_GENITIVE"]

# Колонки СТАРИЙ_СПИСОК: підрозділ повністю, номер посади, Посада, ВОС, звання за штатом, звання фактичне, ПІБ
PERSONEL_LIST_COLUMNS_LETTERS_OLD = ['F', 'J', 'K', 'M', 'N', 'O', 'P']

# Колонки НОВИЙ_СПИСОК: ті самі поля, що й у старому, лише зсунуті
PERSONEL_LIST_COLUMNS_LETTERS_NEW = ['P', 'Q', 'R', 'T', 'U', 'V', 'W']

TRANSFER_LIST_SHEET_NAME = 'Аркуш1'
# Колонки mass_movement: номер посади, з якої переміщується особа; номер посади, на яку переміщується;
# командир, який клопоче командиру батальйону, у старому й у новому штаті; командир батальйону в старому й у новому штаті
TRANSFER_LIST_FILE_COLUMNS_LETTERS = ['A', 'B', 'C', 'D', 'E', 'F']

TASK_LIST_SHEET_NAME = 'Аркуш1'
TVO_LIST_SHEET_NAME = 'Аркуш2'
# Колонки ЗАДАЧІ, Аркуш1: Посада, посада, ПІБ - у називному, родовому й давальному відмінках
TASK_LIST_FILE_COLUMNS_LETTERS = ['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H', 'I']
# Колонки ЗАДАЧІ, Аркуш2 (ТВО): Підрозділ, ПОСАДА, Start, End, ЗВАННЯ, ПІБ, ТВО, №old, №new, old TVO Active, new TVO Active
TVO_LIST_COLUMNS_LETTERS = ['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H', 'I', 'J', 'K']

OUTPUT_DIR = 'output'

# Відмінки для звання
RANKS = {
    "підполковник": "підполковника",
    "майор": "майора",
    "капітан": "капітана",
    "лейтенант": "лейтенанта",
    "старший лейтенант": "старшого лейтенанта",
    "молодший лейтенант": "молодшого лейтенанта",
    "сержант": "сержанта",
    "старший сержант": "старшого сержанта",
    "молодший сержант": "молодшого сержанта",
    "майстер-сержант": "майстер-сержанта",
    "штаб-сержант": "штаб-сержанта",
    "матрос": "матроса",
    "старший матрос": "старшого матроса",
    "головний сержант": "головного сержанта",
    "старший лейтенант медичної служби": "старшого лейтенанта медичної служби"
}

COMMANDER_POSITIONS = {
    "Командир взводу": {
        "родовий": "Командира взводу",
        "давальний": "Командиру взводу"
    },
    "Командир роти": {
        "родовий": "Командира роти",
        "давальний": "Командиру роти"
    },
    "Командир батареї": {
        "родовий": "Командира батареї",
        "давальний": "Командиру батареї"
    },
    "Начальник медичного пункту": {
        "родовий": "Начальника медичного пункту",
        "давальний": "Начальнику медичного пункту"
    },
    "Командир батальйону": {
        "родовий": "Командира батальйону",
        "давальний": "Командиру батальйону"
    },
    "Начальник штабу-заступник командира батальйону": {
        "родовий": "Начальника штабу-заступника командира батальйону",
        "давальний": "Начальнику штабу-заступнику командира батальйону"
    }
}