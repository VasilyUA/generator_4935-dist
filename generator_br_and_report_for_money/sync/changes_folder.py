import copy
import os
import re
from collections import Counter

from InquirerPy.prompts.list import ListPrompt
from openpyxl import Workbook, load_workbook
from openpyxl.cell.cell import MergedCell

from utils.logging_utils import print_green, print_yellow
from utils.folder_picker import pick_folder
from utils.prompts import ask_yes_no as _ask_yes_no
from checker_accounting.checker import SheetRef, check_accounting, _first_worksheet, _read_check_file
from sync.change_styles import CHANGES_SHEET, STYLE_COLUMN, read_saved_styles
from sync.constants_sync import sync_document_numbers_from_folder
from content.report_changes import describe_eligible_changes_months
from content.money_report_helpers import month_nominative_upper, month_genitive_lower
from constants import NUMBER_OF_DOCUMENTS_BRS_EVERY_DAY, NUMBER_OF_DOCUMENTS_BRS_EVERY_WEEK, NUMBER_OF_DOCUMENTS_BRS_SAVE

# Один файл на місяць: "changes_06_ОБЛІК.xlsx" (чи .xlsm) прямо в changes/ - з
# аркушами prev (облік, як був) і actual (як має бути); аркуш changes (їхня
# звірка) програма пише в той самий файл - підтверджено користувачем.
_CHANGES_BOOK_RE = re.compile(r'^changes_(\d{2})_ОБЛІК\.(xlsx|xlsm)$', re.IGNORECASE)
PREV_SHEET = "prev"
ACTUAL_SHEET = "actual"
# Колишній вигляд: тека changes/MM з окремими "prev_06_ОБЛІК.xlsx"/
# "actual_06_ОБЛІК.xlsm" - складається в один файл сам (_migrate_old_month_folder).
_OLD_PAIR_FILENAME_RE = re.compile(r'^(prev|actual)_(\d{2})_ОБЛІК\.(xlsx|xlsm)$', re.IGNORECASE)


def _ask_content_search_scope():
    """"Усі документи" (ЩОДЕННА + ЗАВДАННЯ) чи "лише ЗАВДАННЯ" (менша, швидша
    вибірка) - режим content.document_content_search.find_person_document_references
    для пункту 100 (єдиного пункту, де підстава будується з реальної згадки ПІБ
    людини в тексті файлу, а не з дати - див. content/report_changes.py)."""
    return ListPrompt(
        message="Шукати підстави за прізвищем: усі документи (ЩОДЕННА + ЗАВДАННЯ) чи лише ЗАВДАННЯ?",
        choices=[
            {"name": "Усі документи (ЩОДЕННА + ЗАВДАННЯ)", "value": "all"},
            {"name": "Лише ЗАВДАННЯ", "value": "only_task"},
        ],
        default="all",
    ).execute()


_MONTH_DIR_RE = re.compile(r'^\d{2}$')

# "1 change", "2 change", ... - окремі "пакети" змін, кожен - зі СВОЇМИ файлами
# changes_MM_ОБЛІК.xlsx всередині - підтверджено користувачем: коли changes/ має
# підпапки такого вигляду (замість файлів НАПРЯМУ), спершу питається, ЯКИЙ САМЕ
# пакет використати.
_CHANGE_BATCH_DIR_RE = re.compile(r'^(\d+)\s*change$', re.IGNORECASE)


def _find_change_batch_folders(changes_dir):
    """Повертає [(номер, назва, повний_шлях), ...] для підпапок виду '1 change',
    '2 change', ... з changes_dir, відсортовані від БІЛЬШОГО номера пакета до
    меншого (найновіший пакет - природний default вибору, той самий принцип,
    що й sync.stage_folder.find_stage_folders)."""
    batches = []
    for entry in sorted(os.listdir(changes_dir)):
        full_path = os.path.join(changes_dir, entry)
        if not os.path.isdir(full_path):
            continue
        match = _CHANGE_BATCH_DIR_RE.match(entry)
        if match:
            batches.append((int(match.group(1)), entry, full_path))

    batches.sort(key=lambda batch: batch[0], reverse=True)
    return batches


def _has_direct_changes(changes_dir):
    """Чи є в changes_dir НАПРЯМУ файли changes_MM_ОБЛІК.xlsx (чи теки-місяці
    колишнього вигляду, напр. '05') - для перевірки конфлікту з
    _find_change_batch_folders (обидва варіанти одночасно - неоднозначно, яку
    структуру використовувати)."""
    for entry in os.listdir(changes_dir):
        full_path = os.path.join(changes_dir, entry)
        if os.path.isfile(full_path) and _CHANGES_BOOK_RE.match(entry):
            return True
        if os.path.isdir(full_path) and _MONTH_DIR_RE.match(entry):
            return True
    return False


def _resolve_changes_dir(changes_dir):
    """Якщо changes_dir має файли changes_MM_ОБЛІК.xlsx НАПРЯМУ - повертає
    changes_dir БЕЗ ЗМІН (звичайна, "пласка" структура). Якщо НАТОМІСТЬ має
    підпапки-пакети (_find_change_batch_folders, '1 change'/'2 change'/...) -
    питає, який пакет використати (найновіший - за замовчуванням), і повертає
    шлях ДО НЬОГО (у ньому - свої файли changes_MM_ОБЛІК.xlsx).

    ОБИДВА варіанти одночасно в ОДНІЙ changes_dir - неоднозначно, яку
    структуру застосовувати - підтверджено користувачем: "не може одночасно
    знаходитись" - явне жовте попередження, None (розділ "Прошу внести
    зміни..." пропускається цілком, як і при відсутній/порожній changes_dir).

    None також повертається, якщо є пакети, але жодного не обрано (скасовано
    вибір) - з окремим попередженням."""
    change_batches = _find_change_batch_folders(changes_dir)

    if change_batches and _has_direct_changes(changes_dir):
        print_yellow(
            f"У папці '{changes_dir}' одночасно є файли змін (напр. 'changes_05_ОБЛІК.xlsx') і "
            f"підпапки-пакети змін (напр. '1 change') - неоднозначно, яку структуру "
            f"використати. Лишіть у цій папці щось одне: або файли змін напряму, або "
            f"пакети змін (кожен - зі своїми файлами змін всередині)."
        )
        return None

    if not change_batches:
        return changes_dir

    choice = ListPrompt(
        message="Оберіть папку зі змінами:",
        choices=[{"name": name, "value": full_path} for _num, name, full_path in change_batches],
        default=change_batches[0][2],
    ).execute()
    if not choice:
        print_yellow("Папку зі змінами не обрано - розділ 'Прошу внести зміни...' пропущено.")
        return None
    return choice


def _folder_name_matches_month(folder, month_token):
    """Токен місяця (2-цифровий, напр. "06") АБО назва місяця українською -
    називний відмінок ("Червень", month_nominative_upper) чи родовий ("червня",
    month_genitive_lower), БЕЗ урахування регістру - хоч ОДНЕ з цього має
    міститись у НАЗВІ САМОЇ обраної папки (basename, без решти шляху) - захист
    від випадкового вибору папки з документами ІНШОГО місяця (напр. переплутали
    папку, чи в діалозі лишився шлях з минулого разу) для питання "Оберіть
    папку з документами за {місяць}?" - підтверджено користувачем.

    РЕАЛЬНИЙ БАГ (виправлено): спершу перевірявся ЛИШЕ цифровий токен - папка,
    названа буквально словом місяця без жодної цифри (напр. просто "липень"),
    помилково відхилялась як "не той місяць", хоча вона й була саме тим
    місяцем. Перевіряється лише назва папки, а не вміст файлів усередині
    (їхні власні дати звіряються пізніше, при самому пошуку -
    content.document_content_search)."""
    basename = os.path.basename(folder.rstrip("\\/")).lower()
    month_int = int(month_token)
    candidates = (month_token, month_nominative_upper(month_int).lower(), month_genitive_lower(month_int))
    return any(candidate in basename for candidate in candidates)


def _book_path(changes_dir, token):
    return os.path.join(changes_dir, f"changes_{token}_ОБЛІК.xlsx")


def _old_month_pair(month_dir, token):
    """(prev, actual) - файли теки-місяця колишнього вигляду (prev_MM_ОБЛІК/
    actual_MM_ОБЛІК); None - теки без повної однозначної пари (з жовтим
    попередженням, якщо в ній узагалі є такі файли)."""
    found = {}
    for filename in sorted(os.listdir(month_dir)):
        match = _OLD_PAIR_FILENAME_RE.match(filename)
        if match and match.group(2) == token and os.path.isfile(os.path.join(month_dir, filename)):
            found.setdefault(match.group(1).lower(), []).append(os.path.join(month_dir, filename))
    if not found:
        return None
    if any(len(paths) > 1 for paths in found.values()) or set(found) != {PREV_SHEET, ACTUAL_SHEET}:
        print_yellow(
            f"⚠ Тека {month_dir} колишнього вигляду: потрібні рівно по одному prev_{token}_ОБЛІК і "
            f"actual_{token}_ОБЛІК - складіть їх аркушами «{PREV_SHEET}» і «{ACTUAL_SHEET}» у "
            f"{_book_path(os.path.dirname(month_dir), token)} самі."
        )
        return None
    return found[PREV_SHEET][0], found[ACTUAL_SHEET][0]


def _copy_sheet(source, target):
    """Значення (без формул), оформлення, ширини колонок, висоти рядків,
    об'єднання, закріплення й умовне форматування аркуша source - в target
    (аркуш іншої книги: openpyxl копіює аркуші лише в межах однієї книги)."""
    for row in source.iter_rows():
        for cell in row:
            if isinstance(cell, MergedCell):
                continue
            new_cell = target.cell(row=cell.row, column=cell.column, value=cell.value)
            if cell.has_style:
                new_cell.font = copy.copy(cell.font)
                new_cell.fill = copy.copy(cell.fill)
                new_cell.border = copy.copy(cell.border)
                new_cell.alignment = copy.copy(cell.alignment)
                new_cell.protection = copy.copy(cell.protection)
                new_cell.number_format = cell.number_format
    for letter, dimension in source.column_dimensions.items():
        target.column_dimensions[letter].width = dimension.width
        target.column_dimensions[letter].hidden = dimension.hidden
    for number, dimension in source.row_dimensions.items():
        target.row_dimensions[number].height = dimension.height
        target.row_dimensions[number].hidden = dimension.hidden
    for merged in source.merged_cells.ranges:
        target.merge_cells(str(merged))
    target.freeze_panes = source.freeze_panes
    for formatting in source.conditional_formatting:
        for rule in formatting.rules:
            target.conditional_formatting.add(str(formatting.sqref), rule)


def _migrate_old_month_folder(changes_dir, month_dir, token):
    """Тека-місяць колишнього вигляду (changes/MM/prev_MM_ОБЛІК.xlsx +
    actual_MM_ОБЛІК.xlsx) -> один файл changes/changes_MM_ОБЛІК.xlsx з аркушами
    «prev» і «actual» (перші аркуші з таблицею тих файлів). Лише якщо
    прочитаний назад файл дає рівно ті самі люди й дні, тека прибирається
    (разом із колишнім згенерованим changes_MM_ОБЛІК.xlsx у ній); інакше
    новий файл видаляється, тека лишається - з жовтим попередженням.
    Підтверджено користувачем: замість трьох файлів у теці - один файл на місяць."""
    pair = _old_month_pair(month_dir, token)
    if pair is None:
        return
    target = _book_path(changes_dir, token)
    if os.path.exists(target):
        print_yellow(
            f"⚠ Є і {target}, і тека {month_dir} колишнього вигляду - беру файл, теку не чіпаю "
            "(видаліть її, коли переконаєтесь, що вона не потрібна)."
        )
        return

    workbook = Workbook()
    workbook.remove(workbook.active)
    for role, source_path in zip((PREV_SHEET, ACTUAL_SHEET), pair):
        with open(source_path, "rb") as handle:
            source_workbook = load_workbook(handle, data_only=True)
        _copy_sheet(_first_worksheet(source_workbook, source_path), workbook.create_sheet(role))
    workbook.save(target)

    try:
        same = all(
            _read_check_file(SheetRef(target, role)) == _read_check_file(source_path)
            for role, source_path in zip((PREV_SHEET, ACTUAL_SHEET), pair)
        )
    except ValueError:
        same = False
    if not same:
        os.remove(target)
        print_yellow(f"⚠ Не вдалося скласти теку {month_dir} в один файл без втрат - тека лишається як була.")
        return

    for filename in os.listdir(month_dir):
        if _OLD_PAIR_FILENAME_RE.match(filename) or _CHANGES_BOOK_RE.match(filename):
            os.remove(os.path.join(month_dir, filename))
    left = os.listdir(month_dir)
    if not left:
        os.rmdir(month_dir)
    print_green(
        f"Теку {month_dir} складено в один файл {target} (аркуші «{PREV_SHEET}» і «{ACTUAL_SHEET}»)"
        + (f"; у теці лишились інші файли: {', '.join(left)}." if left else ".")
    )


def _migrate_old_month_folders(changes_dir):
    for entry in sorted(os.listdir(changes_dir)):
        month_dir = os.path.join(changes_dir, entry)
        if os.path.isdir(month_dir) and _MONTH_DIR_RE.match(entry):
            _migrate_old_month_folder(changes_dir, month_dir, entry)


def _sheet_names(path):
    with open(path, "rb") as handle:
        workbook = load_workbook(handle, read_only=True)
        names = list(workbook.sheetnames)
        workbook.close()
    return names


def _find_changes_books(changes_dir):
    """{MM: шлях} - файли changes_MM_ОБЛІК.xlsx (чи .xlsm) у changes_dir, у яких є
    аркуші «prev» і «actual» (регістр не важить). Попереджає (жовтим) і
    пропускає місяць, якщо файлів за нього два (.xlsx і .xlsm) чи бракує аркуша."""
    found = {}
    for entry in sorted(os.listdir(changes_dir)):
        match = _CHANGES_BOOK_RE.match(entry)
        if match and os.path.isfile(os.path.join(changes_dir, entry)):
            found.setdefault(match.group(1), []).append(os.path.join(changes_dir, entry))

    books = {}
    for token, paths in sorted(found.items()):
        if len(paths) > 1:
            print_yellow(f"⚠ За місяць {token} кілька файлів змін ({', '.join(os.path.basename(p) for p in paths)}) - "
                         "пропускаю, лишіть один.")
            continue
        names = {name.strip().casefold() for name in _sheet_names(paths[0])}
        missing = [sheet for sheet in (PREV_SHEET, ACTUAL_SHEET) if sheet not in names]
        if missing:
            print_yellow(
                f"⚠ У файлі {paths[0]} немає аркуша {', '.join(f'«{sheet}»' for sheet in missing)} - зміни за {token} "
                f"пропущено. Потрібні аркуші «{PREV_SHEET}» (облік, як був) і «{ACTUAL_SHEET}» (як має бути)."
            )
            continue
        books[token] = paths[0]
    return books


def _warn_if_month_mismatch(token, source):
    """Попереджає (жовтим), якщо ФАКТИЧНІ дати аркуша source (найчастіша пара
    рік-місяць серед його ж дат) НЕ відповідають місяцю MM з назви файлу (напр.
    у changes_09_ОБЛІК.xlsx поклали облік за інший місяць) - токен лишається
    єдиним джерелом "якого місяця ця пара" для решти коду (content.report_changes
    визначає рік/місяць лише з ФАКТИЧНИХ дат actual, не звіряючись із токеном),
    тож розбіжність варто показати користувачу явно.

    Будь-яка помилка читання тут - мовчки пропускається (prepare_changes_files
    однаково пропустить непридатний аркуш далі, з власним поясненням)."""
    try:
        _people, date_set = _read_check_file(source)
    except Exception:
        return
    if not date_set:
        return
    (year, month), _count = Counter((d.year, d.month) for d in date_set).most_common(1)[0]
    if f"{month:02d}" != token:
        print_yellow(
            f"⚠ У {source} дати здебільшого належать до {month:02d}.{year}, "
            f"а не до місяця {token} (за назвою файлу) - перевірте, чи не переплутано місяць."
        )


def prepare_changes_files(resources_dir):
    """Шукає в {resources_dir}/changes/ файли changes_MM_ОБЛІК.xlsx (.xlsx чи
    .xlsm; MM - 2-цифровий місяць) - один файл на місяць, з аркушами «prev»
    (облік, як був, коли видавали наказ) і «actual» (як має бути) - підтверджено
    користувачем. Для кожного звіряє prev з actual (checker_accounting.
    check_accounting - той самий принцип, що й для resources/check) і пише
    результат аркушем «changes» У ТОЙ САМИЙ файл (з колонкою «Стиль» -
    sync/change_styles.py) - аудиторський артефакт для користувача (щоб одразу
    візуально бачити розбіжності й обрати стиль), а НЕ сировина для самого
    рапорту: сам рапорт (content/report_changes.py) диференціює prev/actual
    напряму, за правилами MONEY_REPORT_CATEGORIES. Файл відкрито в Excel -
    аркуш «changes» не оновлюється (жовте попередження), рапорт однаково
    будується з prev/actual.

    Теки-місяці колишнього вигляду (changes/MM/prev_MM_ОБЛІК + actual_MM_ОБЛІК)
    спершу складаються в такий файл (_migrate_old_month_folders).

    Викликається лише коли обраний режим генерації дійсно потребує цього
    (user_input._CHANGES_CAPABLE_MODES).

    Для кожного аркуша - попереджає (жовтим, _warn_if_month_mismatch), якщо
    його ФАКТИЧНІ дати не відповідають місяцю MM назви файлу.

    Повертає [{"month_token", "prev_path", "actual_path", "changes_path",
    "saved_change_styles"}, ...] (prev_path/actual_path - аркуші, SheetRef;
    changes_path - сам файл), відсортовано за місяцем. Порожній список, якщо
    папки changes немає (з відповідним повідомленням користувачу) чи в ній
    немає жодного придатного файлу.

    Якщо {resources_dir}/changes/ має підпапки-пакети '1 change'/'2 change'/...
    замість файлів НАПРЯМУ - _resolve_changes_dir спершу питає, який пакет
    використати (файли шукаються вже ВСЕРЕДИНІ обраного пакета)."""
    changes_dir = os.path.join(resources_dir, "changes")
    if not os.path.isdir(changes_dir):
        print_yellow(
            f"Створіть папку 'changes' в '{resources_dir}' і покладіть туди на кожен місяць файл "
            f"changes_MM_ОБЛІК.xlsx (напр. changes_05_ОБЛІК.xlsx) з двома аркушами: «{PREV_SHEET}» - облік, "
            f"як був, коли видавали наказ, і «{ACTUAL_SHEET}» - як має бути."
        )
        return []

    changes_dir = _resolve_changes_dir(changes_dir)
    if changes_dir is None:
        return []
    _migrate_old_month_folders(changes_dir)

    results = []
    for token, path in sorted(_find_changes_books(changes_dir).items()):
        prev, actual = SheetRef(path, PREV_SHEET), SheetRef(path, ACTUAL_SHEET)
        _warn_if_month_mismatch(token, prev)
        _warn_if_month_mismatch(token, actual)
        # Аркуш «changes» перестворюється - вибраний раніше стиль змін (колонка
        # «Стиль», sync/change_styles.py) зчитується з нього ще до того.
        saved_change_styles = read_saved_styles(path)
        try:
            check_accounting(
                output_path=path, output_sheet=CHANGES_SHEET, file_paths=[prev, actual],
                extra_person_columns=(STYLE_COLUMN,),
            )
        except PermissionError as error:
            print_yellow(f"⚠ Аркуш «{CHANGES_SHEET}» не оновлено: {error}. Рапорт однаково будується з prev/actual.")
        except ValueError as error:
            print_yellow(f"⚠ {error} - зміни за {token} пропущено.")
            continue
        results.append({
            "month_token": token, "prev_path": prev, "actual_path": actual, "changes_path": path,
            "saved_change_styles": saved_change_styles,
        })
    return results


def prompt_grounds_folders_for_changes(changes_file_pairs):
    """Для КОЖНОГО місяця, за який справді будуються "зміни" в рапорті
    (content.report_changes.describe_eligible_changes_months - той самий критерій
    "елігібельності", що й сам рапорт використовує) - окреме питання "Оберіть папку
    з документами (підставами) за {місяць}?": номери БАТ/БЗ поточного місяця вже
    відомі (constants.py заповнює їх при виборі місяця генерації), а ось підстави
    для ПОПЕРЕДНЬОГО місяця, який амендується заднім числом, - ні, тому їх треба
    зчитати окремо, за потреби, з іншої папки документів на кожен такий місяць.

    persist=False, original_*_keys=[] (НЕ поточні ключі словника!): цей словник
    представляє ПОТОЧНИЙ обраний місяць генерації (напр. липень), а тут читається
    папка ЗОВСІМ ІНШОГО, попереднього місяця (напр. червень) - лише щоб заповнити
    номери БАТ/БЗ ЦИХ (червневих) дат у пам'яті для рендеру розділу "Прошу внести
    зміни...". Якщо тут передати ПОТОЧНІ ключі (як для поточного місяця), крок
    "очищення застарілих дат" у sync_document_numbers_from_folder помилково обнулив
    би ВЖЕ заповнені номери поточного (липневого) місяця - жодна липнева дата не
    знайшлася б серед файлів червневої папки. Так само constants.py на диску НЕ
    повинен переписуватись через сторонню, минулу папку - лише сам рендер поточного
    запуску має бачити ці номери.

    content_search_folder/content_search_scope записуються прямо в pair (той
    самий словник, що вже проходить через changes_file_pairs аж до
    content.report_changes.build_changes_entries) - для пунктів 100/170
    (content.report_changes._FOLDER_BASED_GROUNDS_POINTS, єдиних, де підстава -
    реальна згадка ПІБ людини в тексті файлу, а не дата).

    Якщо за якийсь місяць папку так і НЕ обрано (відповіли "Ні", чи відповіли
    "Так", але скасували вибір папки), АБО обрано папку, чия НАЗВА не містить
    ні токен цього місяця, ні його українську назву (_folder_name_matches_month -
    підтверджено користувачем: захист від випадкового вибору папки ІНШОГО
    місяця) - явне жовте
    попередження САМЕ з назвою цього місяця (а не загальне, без прив'язки до
    місяця, як раніше) і папка ВІДХИЛЯЄТЬСЯ (як і "не обрано" вище, а не
    приймається попри розбіжність) - підтверджено користувачем: підстава за цей
    місяць лишиться порожньою (крім MONEY_REPORT_GENERAL_REFERENCES_LOG_WAR/_BN,
    якщо їхній період перетинається з цим місяцем - вони й так завжди
    підставляються, незалежно від обраної папки)."""
    for pair, label in describe_eligible_changes_months(changes_file_pairs):
        if not _ask_yes_no(f"Оберіть папку з документами (підставами) за {label}?", False):
            print_yellow(f"⚠ Не обрано підстав за {label} - підстава буде порожньою (окрім загальних посилань).")
            continue

        chosen_folder = pick_folder(f"Оберіть папку з документами за {label}")
        if not chosen_folder:
            print_yellow(f"⚠ Папку не обрано за {label} - синхронізація підстав пропущена, підстава буде порожньою (окрім загальних посилань).")
            continue

        if not _folder_name_matches_month(chosen_folder, pair["month_token"]):
            print_yellow(
                f"⚠ Назва папки '{chosen_folder}' не відповідає місяцю {label} "
                f"(немає ні токена '{pair['month_token']}', ні назви місяця в назві папки) - "
                f"папку відхилено, підстава буде порожньою (окрім загальних посилань)."
            )
            continue

        sync_document_numbers_from_folder(
            chosen_folder, None,
            NUMBER_OF_DOCUMENTS_BRS_EVERY_DAY, [],
            NUMBER_OF_DOCUMENTS_BRS_EVERY_WEEK, [],
            NUMBER_OF_DOCUMENTS_BRS_SAVE, [],
            persist=False,
        )
        pair["content_search_folder"] = chosen_folder
        pair["content_search_scope"] = _ask_content_search_scope()
