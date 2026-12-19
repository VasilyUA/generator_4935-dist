import os
import pandas as pd
from datetime import datetime
from openpyxl.utils import column_index_from_string, get_column_letter

from utils.date_utils import date_to_str
from utils.column_names import TASK_COLUMN_NAME, column_names_of, canonical_column_name
# SUPPORTED_EXTENSIONS/OPTIONAL_PERSONEL_COLUMN_NAMES живуть у constants.py (єдине
# джерело), але constants.py, у свою чергу, викликає detect_personel_list_columns_letters
# (нижче) - імпорт "from constants import ..." тут НАГОРІ файлу створив би циклічний
# імпорт (constants.py ще не встиг би визначити ці значення, коли сам довантажується
# ЧЕРЕЗ цей модуль) - тож обидва значення імпортуються ЛОКАЛЬНО, у місці використання.


# Запасні назви аркуша, якщо очікуваного немає у файлі — перевіряються по
# черзі, у цьому порядку. Навмисно лише НЕЙТРАЛЬНІ дефолтні назви Excel
# (безпечні для БУДЬ-ЯКОГО пошуку аркуша, у будь-якому файлі/викликові) -
# ЗМІСТОВНІ назви (напр. "Табель", назва місяця) сюди НЕ входять, бо вони
# можуть існувати у файлі як СТОРОННІЙ аркуш іншого призначення (напр. файл,
# де шукають "ТВО", може містити аркуш "Табель" з геть іншими даними) - якщо
# додати їх у цей загальний список, пошук "ТВО" міг би помилково "знайти" й
# прочитати звичайний аркуш особового складу як ТВО-дані. Такі, ЗМІСТОВНІ
# запасні назви передаються ОКРЕМО, явно, лише для викликів, що дійсно шукають
# САМЕ аркуш особового складу - див. PERSONEL_LIST_FALLBACK_SHEET_NAMES нижче
# і параметр extra_fallback_sheet_names.
_FALLBACK_SHEET_NAMES = [
    'Аркуш1', 'Аркуш 1', 'Лист1', 'Sheet1', 'Лист 1', 'Sheet 1', 'Лист_1', 'Sheet_1',
    'Лист', 'Sheet', 'Лист 2', 'Sheet 2', 'Лист_2', 'Sheet_2',
]

# Назви місяців (той самий словник, що й content/money_report_helpers.py::
# MONTH_NAMES_NOMINATIVE_UPPER, продубльований тут через ту саму циклічний-
# імпорт причину, що описана вище для SUPPORTED_EXTENSIONS) - PERSONEL_LIST_SHEET_NAME
# завжди називається поточним місяцем (напр. "ТРАВЕНЬ"), тож усі 12 назв - законні
# запасні варіанти САМЕ для аркуша особового складу (не для будь-якого пошуку).
_UKRAINIAN_MONTH_NAMES_UPPER = [
    "СІЧЕНЬ", "ЛЮТИЙ", "БЕРЕЗЕНЬ", "КВІТЕНЬ", "ТРАВЕНЬ", "ЧЕРВЕНЬ",
    "ЛИПЕНЬ", "СЕРПЕНЬ", "ВЕРЕСЕНЬ", "ЖОВТЕНЬ", "ЛИСТОПАД", "ГРУДЕНЬ",
]

# Передається як extra_fallback_sheet_names ЛИШЕ для викликів, що шукають
# аркуш особового складу (PERSONEL_LIST_SHEET_NAME) - "Табель" додано, бо
# саме так називає свій єдиний аркуш ОБЛІК.xlsx сусідній проєкт
# generator_timesheet, ЯКЩО файл скопійований туди вручну, поза штатним
# "Зберегти кудись іще?" діалогом (штатний шлях уже перейменовує аркуш на
# поточний місяць - generator_timesheet/constants.py::MONEY_PROJECT_SHEET_NAME -
# тож зазвичай сюди й не дійде, це лише запасний варіант).
PERSONEL_LIST_FALLBACK_SHEET_NAMES = ['Табель', *_UKRAINIAN_MONTH_NAMES_UPPER]

# Ключ рядка аркуша ПРИДАНІ (read_optional_pridani_sheet) з назвою аркуша -
# для повідомлень, де шукати людину. У рядках табеля його немає.
SHEET_KEY = "_аркуш"

# Передається як extra_fallback_sheet_names ЛИШЕ для викликів, що шукають
# аркуш ТВО (TVO_LIST_SHEET_NAME) - підтверджено користувачем: окремого
# аркуша "ТВО" вже немає, дані про періоди Start/End/ПОСАДА/ПІБ/ТВО (хто
# виконує обов'язки замість кого й коли - get_tvo_commander_periods,
# content/money_report_helpers.py) тепер ведуться прямо в аркуші ПОТОЧНОГО
# місяця (напр. "СЕРПЕНЬ"), окремою таблицею від самого особового складу.
# НАВМИСНО без "Табель" (на відміну від PERSONEL_LIST_FALLBACK_SHEET_NAMES
# вище) - "Табель" тепер аркуш ОСОБОВОГО СКЛАДУ (ПІДРОЗДІЛ/ПОСАДА/ЗВАННЯ/ПІБ +
# дати), структурно ІНШИЙ за ТВО-таблицю (ПОСАДА/Start/End/ЗВАННЯ/ПІБ/ТВО) -
# якби він теж був тут запасним варіантом, TVO_LIST_COLUMNS_LETTERS (літери
# A-G) прочитали б із "Табель" геть не ті колонки (напр. "ЗВАННЯ" замість
# "Start"), а не впали б чистою помилкою.
TVO_LIST_FALLBACK_SHEET_NAMES = list(_UKRAINIAN_MONTH_NAMES_UPPER)


def _normalize_header_text(value):
    """Схлопує БУДЬ-ЯКИЙ пробільний символ (включно з переносом рядка ВСЕРЕДИНІ
    самого заголовка комірки Excel - реальний ОБЛІК.xlsx переносить довгі назви
    колонок на 2 рядки, напр. комірка буквально містить "ПІДСТАВИ\nДЛЯ ІНШИХ
    СИТУАЦІЙ") в ОДИН пробіл - без цього ані пряме порівняння з очікуваною
    назвою (OPTIONAL_PERSONEL_COLUMN_NAMES/_LABEL_COLUMNS), ані прямий доступ
    за ключем (row.get("ПІДСТАВИ ДЛЯ ІНШИХ СИТУАЦІЙ")) не спрацював би - колонка
    мовчки не підхоплювалась би, хоча вона Є у файлі. Не-рядкові значення (дати
    тощо) повертаються без змін."""
    return " ".join(value.split()) if isinstance(value, str) else value


def find_file_with_any_extension(file_path):
    """Якщо файл не знайдено — пробує інші розширення."""
    if os.path.isfile(file_path):
        return file_path

    from constants import SUPPORTED_EXTENSIONS

    base = os.path.splitext(file_path)[0]
    for ext in SUPPORTED_EXTENSIONS:
        candidate = base + ext
        if os.path.isfile(candidate):
            print(f"Файл {file_path} не знайдено, використовую {candidate}")
            return candidate

    raise FileNotFoundError(f"Файл {file_path} не знайдено (також перевірено: {', '.join(base + e for e in SUPPORTED_EXTENSIONS)})")


def _sheet_names(file_path, engine):
    """Назви аркушів; файл одразу закривається. Незакритий pd.ExcelFile
    (openpyxl у режимі read_only) тримає файл відкритим, доки не спрацює
    збирач сміття, - і запис в ОБЛІК.xlsx (content/oblik_columns.py) навмання
    падав би з PermissionError, ніби файл відкритий в Excel."""
    with pd.ExcelFile(file_path, engine=engine) as excel_file:
        return excel_file.sheet_names


def _resolve_sheet_name(file_path, preferred_sheet_name, engine, extra_fallback_sheet_names=None):
    """Кандидати перевіряються по черзі: preferred_sheet_name, потім
    extra_fallback_sheet_names (ЗМІСТОВНІ, специфічні для конкретного пошуку
    назви - напр. "Табель"/назва місяця для аркуша особового складу - той, хто
    викликає, явно знає, що це має бути ЗА ЗМІСТОМ), і ЛИШЕ ПОТІМ - нейтральні
    Excel-дефолти _FALLBACK_SHEET_NAMES ("Аркуш1" тощо).

    РЕАЛЬНИЙ БАГ (виправлено): раніше _FALLBACK_SHEET_NAMES перевірявся ПЕРЕД
    extra_fallback_sheet_names - якщо у файлі, ОКРІМ очікуваного аркуша (напр.
    перейменованого на "Табель"), випадково існував і сторонній аркуш на кшталт
    "Аркуш1" (без жодного стосунку до особового складу - лишився від копіювання
    тексту абощо), пошук помилково "знаходив" САМЕ його - "Аркуш1" збігався
    РАНІШЕ, ніж дійшла черга до "Табель", хоча останній - ЯВНО правильний
    (містить колонки з датами, тоді як "Аркуш1" - ні). Змістовна, надана
    викликачем підказка - завжди сильніший сигнал, ніж збіг з нейтральною
    типовою назвою Excel."""
    available_sheets = _sheet_names(file_path, engine)
    ordered_fallbacks = list(extra_fallback_sheet_names or []) + _FALLBACK_SHEET_NAMES
    candidates = [preferred_sheet_name] + [s for s in ordered_fallbacks if s != preferred_sheet_name]

    for candidate in candidates:
        if candidate in available_sheets:
            return candidate

    raise ValueError(
        f"У файлі {file_path} не знайдено жодного з очікуваних аркушів ({', '.join(str(c) for c in candidates)}). "
        f"Наявні аркуші: {', '.join(str(s) for s in available_sheets)}"
    )


def excel_col_to_index(col):
    """Перетворює Excel-літеру (наприклад, 'A', 'Z', 'AA', 'AD') у індекс (0-відлік)."""
    return column_index_from_string(col.upper()) - 1


def index_to_excel_col(index):
    """Перетворює індекс (0-відлік) у Excel-літеру (наприклад, 0 -> 'A', 26 -> 'AA')."""
    return get_column_letter(index + 1)


# Іменовані колонки, які підхоплюються, ЯКЩО вони є в ОБЛІК.xlsx (десь після
# fixed_columns_count, незалежно від позиції відносно дат) - за замовчуванням
# ПІДСТАВА/ПІДСТАВИ (content.money_report_helpers.build_pidstavy_extra_grounds_by_person:
# персональна підстава для конкретної людини, додається до "Підстава для
# виплати"/"для не виплати" для БУДЬ-ЯКОГО пункту рапорту). Обидва написання
# (однина й множина) підтримуються, бо реальний ОБЛІК.xlsx використовує
# однину ("ПІДСТАВА"). Немає жодної з цих колонок у файлі - просто не
# підхоплюється, без жодної помилки. Значення живе в constants.py - тут лише
# default=None (не саму константу, щоб уникнути циклічного імпорту, див.
# коментар вгорі файлу), реальне значення підставляється нижче в тілі функції.


def _detect_columns_letters_for_resolved_sheet(file_path, resolved_sheet_name, engine, month, year, fixed_columns_count, optional_column_names):
    """Спільна серцевина для detect_personel_list_columns_letters/
    detect_optional_sheet_columns_letters - рахує літери колонок ДЛЯ ВЖЕ
    визначеного (наявного) аркуша resolved_sheet_name: перші
    fixed_columns_count колонок + дати обраного місяця/року + будь-яка з
    optional_column_names. Повертає None, якщо колонок з датами не знайдено -
    що з цим робити (кинути помилку чи мовчки пропустити) вирішує ВИКЛИКАЧ,
    бо це залежить від того, ОБОВ'ЯЗКОВИЙ цей аркуш чи ні."""
    header = pd.read_excel(file_path, sheet_name=resolved_sheet_name, engine=engine, nrows=0)
    columns = list(header.columns)

    fixed_letters = [index_to_excel_col(i) for i in range(min(fixed_columns_count, len(columns)))]

    month_int = int(month)
    year_int = int(year)

    date_columns = [
        (col.day, index_to_excel_col(i))
        for i, col in enumerate(columns)
        if i >= fixed_columns_count
        and isinstance(col, (pd.Timestamp, datetime))
        and col.month == month_int
        and col.year == year_int
    ]
    date_columns.sort(key=lambda item: item[0])
    date_letters = [letter for _, letter in date_columns]

    if not date_letters:
        return None

    # Назви з реєстру - у будь-якій формі (utils/column_names.py), а заголовок порівнюється
    # без урахування регістру й пробілів: "Підстави медичні на 10К" знайде колонку з
    # реєстру "ПІДСТАВИ МЕДИЧНІ НА 10К", так само як і "ПІДСТАВИ\nМЕДИЧНІ НА 10К" з файлу.
    wanted_names = set(column_names_of(optional_column_names))
    optional_letters = [
        index_to_excel_col(i)
        for i, col in enumerate(columns)
        if i >= fixed_columns_count and isinstance(col, str) and canonical_column_name(col) in wanted_names
    ]

    return fixed_letters + date_letters + optional_letters


def detect_personel_list_columns_letters(file_path, sheet_name, month, year, fixed_columns_count=4, optional_column_names=None):
    """
    Автоматично визначає літери колонок у файлі ОБЛІК.xlsx:
    перші `fixed_columns_count` колонок (ПІДРОЗДІЛ, ПОСАДА, звання фактичне, ПІБ)
    + колонки з датами обраного місяця/року, відсортовані за днем
    + будь-яка з optional_column_names (за назвою заголовка, у будь-якій позиції
    після fixed_columns_count), якщо вона є у файлі. optional_column_names=None
    (за замовчуванням) -> constants.OPTIONAL_PERSONEL_COLUMN_NAMES.

    Завжди шукає САМЕ аркуш особового складу, тож додає
    PERSONEL_LIST_FALLBACK_SHEET_NAMES (Табель/назви місяців) до запасних
    варіантів - на відміну від read_datafile/read_optional_datafile, де це
    вирішує викликач (не кожен виклик читає саме особовий склад).
    """
    if optional_column_names is None:
        from constants import OPTIONAL_PERSONEL_COLUMN_NAMES
        optional_column_names = OPTIONAL_PERSONEL_COLUMN_NAMES

    file_path = find_file_with_any_extension(file_path)
    ext = os.path.splitext(file_path)[1].lower()
    engine = 'xlrd' if ext == '.xls' else 'openpyxl'
    resolved_sheet_name = _resolve_sheet_name(file_path, sheet_name, engine, PERSONEL_LIST_FALLBACK_SHEET_NAMES)

    letters = _detect_columns_letters_for_resolved_sheet(
        file_path, resolved_sheet_name, engine, month, year, fixed_columns_count, optional_column_names,
    )
    if letters is None:
        month_int, year_int = int(month), int(year)
        raise ValueError(
            f"У файлі {file_path} (аркуш {resolved_sheet_name}) не знайдено колонок з датами "
            f"за {month_int:02d}.{year_int}."
        )
    return letters


def read_optional_pridani_sheet(file_path, sheet_name, month, year):
    """Читає аркуш "ПРИДАНІ" (приданий особовий склад - constants.PRIDANI_SHEET_NAME)
    У САМОМУ ОБЛІК.xlsx - НАВМИСНО НЕ за позицією колонок, як "Табель"
    (перші 4 фіксовані + дати) - реальний файл довів, що структура ЗОВСІМ
    інша: "№ з/п"/"ПІДРОЗДІЛ" (походження людини)/"ПРИДАНИЙ ДО" (до якого
    підрозділу ЦЬОГО батальйону прикріплено)/"ВІЙСЬКОВЕ ЗВАННЯ"/"ПІБ"/дати
    прибуття-вибуття/НАЯВНІСТЬ/БЧС/... і ЛИШЕ ПІСЛЯ всього цього - дні місяця
    (ті самі значення 30/70/100/170 тощо, що й "Табель") - "ПОСАДА" немає
    ВЗАГАЛІ. Спроба читати за позицією (як спочатку) давала рядки з хибними
    ключами (перші 4 колонки замість ПІДРОЗДІЛ/ПОСАДА/ЗВАННЯ/ПІБ) і падала з
    KeyError на 'ПОСАДА' у content/br_general_catalog.py - виявлено
    користувачем на реальному прикладі. Тому колонки шукаються ЗА НАЗВОЮ.

    Повертає [] (а не None/помилку), якщо аркуша немає, немає колонки "ПІБ",
    чи немає колонок з датами обраного місяця - приданий особовий склад
    просто відсутній, як і при відсутності будь-якого іншого опційного аркуша.

    Рядки результату мають ТІ САМІ ключі, що й звичайний особовий склад
    ("ПІДРОЗДІЛ"/"ПОСАДА"/"ЗВАННЯ"/"ПІБ" + дати), щоб content/br_general_catalog.py
    працював з ними без жодних змін:
    - "ПІДРОЗДІЛ" - САМЕ колонка "до якого підрозділу ЦЬОГО батальйону
      прикріплено" (ті самі, впізнавані коди підрозділів, що й у звичайного
      особового складу, включно з "Категорією в рапорті" підрозділу -
      resolve_status_category)
      - для групування в БР за секціями САМЕ цього батальйону; власне
      походження людини (перша колонка "ПІДРОЗДІЛ" аркуша) для БР значення
      не має. Заголовок цієї колонки в реальному файлі міняється - приймається
      і "ПРИДАНИЙ ДО" (як спочатку), і "В ЯКОМУ ПІДРОЗДІЛІ" (актуальна назва -
      _letter_for_any нижче, той самий принцип, що й кілька написань у полі
      "column_basis_from_tracking" категорій у constants.py).
    - "ЗВАННЯ" - "ВІЙСЬКОВЕ ЗВАННЯ".
    - "ПОСАДА" - порожній рядок (приданий особовий склад посади в ЦЬОМУ
      батальйоні не має - лише звання й підрозділ, до якого прикріплений)."""
    file_path = find_file_with_any_extension(file_path)
    ext = os.path.splitext(file_path)[1].lower()
    engine = 'xlrd' if ext == '.xls' else 'openpyxl'

    available_sheets = _sheet_names(file_path, engine)
    if sheet_name not in available_sheets:
        return []

    header = pd.read_excel(file_path, sheet_name=sheet_name, engine=engine, nrows=0)
    normalized_columns = [_normalize_header_text(col) if isinstance(col, str) else col for col in header.columns]

    def _letter_for(name):
        index = next((i for i, col in enumerate(normalized_columns) if col == name), None)
        return index_to_excel_col(index) if index is not None else None

    def _letter_for_any(names):
        """Як _letter_for, але приймає КІЛЬКА можливих назв заголовка (той самий
        принцип, що й "column_basis_from_tracking" у constants.py - реальний файл
        міняє точне написання колонки з часом) -
        перша назва зі списку, що справді є у файлі, вирішує. РЕГРЕСІЯ (виявлено
        користувачем на реальному прикладі): колонка "ПРИДАНИЙ ДО" (до якого
        підрозділу ЦЬОГО батальйону прикріплено) у реальному файлі зараз
        називається "В ЯКОМУ ПІДРОЗДІЛІ" - з буквальним пошуком лише "ПРИДАНИЙ ДО"
        ця колонка НІКОЛИ не знаходилась, "ПІДРОЗДІЛ" кожного приданого виходив
        порожнім, і жоден з них не потрапляв у жодну секцію БР/ЖБД (порожній
        рядок не збігається НІ З ОДНИМ кодом підрозділу)."""
        for name in names:
            letter = _letter_for(name)
            if letter is not None:
                return letter
        return None

    pib_letter = _letter_for("ПІБ")
    if pib_letter is None:
        return []

    month_int, year_int = int(month), int(year)
    date_letters = [
        index_to_excel_col(i) for i, col in enumerate(normalized_columns)
        if isinstance(col, (pd.Timestamp, datetime)) and col.month == month_int and col.year == year_int
    ]
    if not date_letters:
        return []

    pidrozdil_letter = _letter_for_any(("ПРИДАНИЙ ДО", "В ЯКОМУ ПІДРОЗДІЛІ"))
    zvannya_letter = _letter_for("ВІЙСЬКОВЕ ЗВАННЯ")
    # Завдання з БЧС для БР "вхід вихід" (content/oblik_columns.py) - за
    # назвою, як і в табелі.
    def _index_of(name):
        return next((i for i, col in enumerate(normalized_columns)
                     if isinstance(col, str) and canonical_column_name(col) == canonical_column_name(name)), None)

    named_indexes = {name: _index_of(name) for name in (TASK_COLUMN_NAME,)}
    named_letters = [index_to_excel_col(index) for index in named_indexes.values() if index is not None]
    use_letters = [letter for letter in (pidrozdil_letter, zvannya_letter, pib_letter) if letter is not None] + named_letters + date_letters

    raw_rows = read_datafile(file_path, sheet_name, use_letters).get("rows", [])

    date_column_names = [normalized_columns[excel_col_to_index(letter)] for letter in date_letters]
    # Яке САМЕ написання заголовка справді знайшлось (_letter_for_any вище) -
    # raw_row ключований РЕАЛЬНИМ текстом заголовка з файлу (той самий принцип,
    # що й date_column_names вище), а не завжди "ПРИДАНИЙ ДО" - інакше
    # raw_row.get("ПРИДАНИЙ ДО") мовчки повертав би None (і "" у результаті)
    # навіть тоді, коли колонку вже ЗНАЙДЕНО за альтернативною назвою.
    pidrozdil_column_name = normalized_columns[excel_col_to_index(pidrozdil_letter)] if pidrozdil_letter is not None else None

    def _blank_if_missing(value):
        # pd.isna(value) на не-float значеннях (напр. рядку) сама по собі
        # безпечна (повертає False), тож окрема isinstance-перевірка тут не
        # потрібна - на відміну від "ПІБ" нижче, де None/NaN означає "пропустити
        # рядок цілком", а не просто "порожнє значення поля".
        return "" if value is None or pd.isna(value) else value

    result = []
    for raw_row in raw_rows:
        pib = raw_row.get("ПІБ")
        if pib is None or (isinstance(pib, float) and pd.isna(pib)):
            continue
        # str+strip (не лише для перевірки на порожність, а й для самого
        # значення, що йде в result) - реальний файл довів: випадковий зайвий
        # пробіл у клітинці ПІБ (людська помилка вводу) робить ідентичність
        # людини НЕСУМІСНОЮ з тим самим ПІБ, витягнутим з тексту вже
        # згенерованого документа (там пробіл перед ";" завжди відкидається
        # regex-ом) - людина мовчки не проходила жодну звірку "хто ще
        # валідний" (test_no_unexpected_pib_in_daily_br), хоч насправді мала.
        pib = str(pib).strip()
        if not pib:
            continue
        row = {
            "ПІДРОЗДІЛ": _blank_if_missing(raw_row.get(pidrozdil_column_name)),
            "ПОСАДА": "",
            "ЗВАННЯ": _blank_if_missing(raw_row.get("ВІЙСЬКОВЕ ЗВАННЯ")),
            "ПІБ": pib,
            # Звідки рядок - для повідомлень (напр. статус, якого немає в
            # налаштуваннях БР "вхід вихід": людину шукати саме тут).
            SHEET_KEY: sheet_name,
        }
        for name, index in named_indexes.items():
            if index is not None:
                row[name] = _blank_if_missing(raw_row.get(normalized_columns[index]))
        for date_column_name in date_column_names:
            row[date_column_name] = raw_row.get(date_column_name)
        result.append(row)
    return result


def read_previous_day_values(file_path, sheet_name, month, year, pib_header="ПІБ", extra_fallback_sheet_names=None):
    """{ПІБ (як у файлі, без зайвих пробілів): значення} - колонка ОСТАННЬОГО дня
    місяця ПЕРЕД обраним (напр. 31.10 у табелі за листопад). Решта програми
    читає лише дні обраного місяця, а БР "вхід вихід" за цей день (людина 31.10
    ще в районі зосередження, а 01.11 - вже на 100) складається саме в запуску
    за листопад. Аркуша, колонки ПІБ чи колонки цього дня немає - {}."""
    try:
        file_path = find_file_with_any_extension(file_path)
    except FileNotFoundError:
        return {}
    ext = os.path.splitext(file_path)[1].lower()
    engine = 'xlrd' if ext == '.xls' else 'openpyxl'
    try:
        resolved_sheet_name = _resolve_sheet_name(file_path, sheet_name, engine, extra_fallback_sheet_names)
    except ValueError:
        return {}
    data = pd.read_excel(file_path, sheet_name=resolved_sheet_name, engine=engine)
    data.columns = [_normalize_header_text(col) for col in data.columns]
    month_int, year_int = int(month), int(year)
    previous_month, previous_year = (12, year_int - 1) if month_int == 1 else (month_int - 1, year_int)
    previous_day = (pd.Timestamp(year_int, month_int, 1) - pd.Timedelta(days=1)).day
    day_column = next((col for col in data.columns if isinstance(col, (pd.Timestamp, datetime))
                       and (col.year, col.month, col.day) == (previous_year, previous_month, previous_day)), None)
    if day_column is None or pib_header not in data.columns:
        return {}
    result = {}
    for pib, value in zip(data[pib_header], data[day_column]):
        if not isinstance(pib, str) or not pib.strip():
            continue
        result[" ".join(pib.split())] = None if value is None or (isinstance(value, float) and pd.isna(value)) else value
    return result


def resolve_sheet_name(file_path, sheet_name, extra_fallback_sheet_names=None):
    """Той аркуш, який прочитає read_datafile з тими самими аргументами (для
    запису в нього - content/oblik_columns.py)."""
    file_path = find_file_with_any_extension(file_path)
    engine = 'xlrd' if os.path.splitext(file_path)[1].lower() == '.xls' else 'openpyxl'
    return _resolve_sheet_name(file_path, sheet_name, engine, extra_fallback_sheet_names)


def read_datafile(file_path, sheet_name, use_cols_letters, date_can_be_empty=False, extra_fallback_sheet_names=None):
    file_path = find_file_with_any_extension(file_path)

    ext = os.path.splitext(file_path)[1].lower()
    engine = 'xlrd' if ext == '.xls' else 'openpyxl'

    resolved_sheet_name = _resolve_sheet_name(file_path, sheet_name, engine, extra_fallback_sheet_names)

    print(f"Read document {file_path}, {resolved_sheet_name}...")
    data = pd.read_excel(file_path, sheet_name=resolved_sheet_name, engine=engine)
    # Нормалізує заголовки колонок (_normalize_header_text) ПРЯМО на DataFrame,
    # ОДИН раз, тут - інакше рядок з перенесеним заголовком (див. її docstring)
    # ставав би ключем результату з "живим" переносом рядка всередині, і жоден
    # прямий row.get("ПІДСТАВИ ДЛЯ ІНШИХ СИТУАЦІЙ") ніде далі його не знайшов би.
    data.columns = [_normalize_header_text(col) for col in data.columns]

    columns_data = [excel_col_to_index(letter) for letter in use_cols_letters]
    column_names = [data.columns[i] for i in columns_data]

    return get_data(data, column_names, date_can_be_empty)


def read_optional_datafile(file_path, sheet_name, use_cols_letters, date_can_be_empty=False, sheet_can_be_missing=False, extra_fallback_sheet_names=None):
    """Як read_datafile, але якщо файл відсутній — не падає, а повертає порожній
    список рядків. sheet_can_be_missing=True — так само, якщо файл є, але в
    ньому немає ані sheet_name, ані жодного із запасних (_resolve_sheet_name
    підіймає ValueError) - для аркушів, чия відсутність САМА ПО СОБІ означає
    "немає таких даних", а не помилку файлу (напр. аркуш "ТВО" у файлі,
    збереженому сусіднім проєктом generator_timesheet, який про ТВО не знає
    взагалі). За замовчуванням False, щоб помилка в назві аркуша й далі
    падала голосно, а не мовчки ігнорувалась."""
    try:
        return read_datafile(file_path, sheet_name, use_cols_letters, date_can_be_empty, extra_fallback_sheet_names).get("rows", [])
    except FileNotFoundError:
        print(f"File {file_path} not found. Skipping.")
        return []
    except ValueError:
        if sheet_can_be_missing:
            print(f"Аркуш {sheet_name} не знайдено у файлі {file_path}. Продовжую без цих даних.")
            return []
        raise


def _cell_value(val):
    """Значення клітинки для рядка даних: дата -> "дд.мм.рррр". Порожня
    клітинка в колонці, де хоч одне інше значення - дата (напр. "ДАТА В СТАТУС
    СПЕЦКОНТИНГЕНТУ", заповнена лише для частини людей), приходить від pandas
    як pd.NaT, а pd.NaT теж проходить isinstance(..., datetime) - тоді None
    (date_to_str(NaT) падав би). Решта - як є: статуси ОБЛІК.xlsx звіряються з
    категоріями книги налаштувань цього проєкту за назвою (книгу налаштувань
    generator_timesheet цей проєкт не читає - спільних модулів немає)."""
    if isinstance(val, (pd.Timestamp, datetime)):
        return date_to_str(val) if not pd.isna(val) else None
    return val


def get_data(transfer_data, columns_transfer, date_can_be_empty=False):
    """date_can_be_empty лишився від колишніх двох гілок, які давно робили те
    саме (порожня дата - None завжди)."""
    rows = [
        {col: _cell_value(row[col]) for col in columns_transfer}
        for _, row in transfer_data[columns_transfer].iterrows()
    ]
    return {"rows": rows, "columns": columns_transfer}
