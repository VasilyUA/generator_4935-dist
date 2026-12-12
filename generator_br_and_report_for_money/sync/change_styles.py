"""Стиль змін за попередні місяці - колонка «Стиль» на аркуші «changes» файлу
resources/changes/changes_MM_ОБЛІК.xlsx (звірка аркушів prev і actual, яку
програма й так пише в той самий файл - без окремих файлів, підтверджено
користувачем).

Кожна людина, у якої за цей місяць є зміни в пунктах Додатків (100/50/30),
оформлюється в рапорті одним із двох стилів (content/report_changes.py):
- "Як у звичайному рапорті" - окремий пункт "Виплатити ... за період з ... по ...";
- "Зміни до наказу" - "Прошу внести зміни в наказ ...": "Додаток N доповнити"
  чи "Викласти в новій редакції".
Автоматично: у prev днів немає - звичайний рапорт, були - зміни до наказу.

Змінити вибір можна в тому самому запуску (двічі запускати скрипт незручно):
після підсумку за місяць - "Змінити стиль змін за ...?": "у файлі" - програма
відкриває changes_MM_ОБЛІК.xlsx (аркуш «changes»), користувач обирає стиль у колонці «Стиль»
навпроти ПІБ (поряд видно, що на що змінилось - зручно, коли людей багато),
зберігає й закриває файл і натискає Enter; "списком" - позначені в консолі -
"як у звичайному рапорті" (зручно, коли людей кілька). Вибране одразу діє в
цьому рапорті й записується в колонку з позначкою "(вибрано)" (автоматичне -
"(автоматично)"). Аркуш «changes» перестворюється при кожному запуску, тож
вибране зчитується з нього ще ДО того (sync/changes_folder.py,
read_saved_styles) і діє далі."""
import os
import tempfile

from InquirerPy.prompts.checkbox import CheckboxPrompt
from InquirerPy.prompts.list import ListPrompt
from openpyxl import load_workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment
from openpyxl.worksheet.datavalidation import DataValidation

from checker_accounting.checker import find_worksheet
from content.money_report_helpers import normalize_name
from content.report_changes import STYLE_CHANGES, STYLE_REGULAR, change_style_candidates, describe_eligible_changes_months
from utils.logging_utils import print_green, print_yellow
from utils.output_folder import open_file

CHANGES_SHEET = "changes"
STYLE_COLUMN = "Стиль"
STYLE_LABELS = {STYLE_REGULAR: "Як у звичайному рапорті", STYLE_CHANGES: "Зміни до наказу"}
AUTO_MARK = "(автоматично)"
CHOSEN_MARK = "(вибрано)"
_AUTO_SHORT = {STYLE_REGULAR: "звичайний рапорт", STYLE_CHANGES: "зміни до наказу"}
_COLUMN_NOTE = (
    "Як оформити людину в рапорті змін за цей місяць: «Як у звичайному рапорті» - окремий пункт «Виплатити ... "
    "за період з ... по ...»; «Зміни до наказу» - «Прошу внести зміни в наказ ...». «(автоматично)» - вибір "
    "програми (у prev днів немає - звичайний рапорт, були - зміни до наказу), «(вибрано)» - вибрано під час "
    "запуску. Обрати зі списку можна й тут - діє з наступного запуску."
)
_CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)


def _cell_text(value):
    return "" if value is None else " ".join(str(value).split())


def style_from_text(text):
    """Текст клітинки "Стиль" -> стиль; порожньо - None (автоматично);
    незрозуміле - ValueError."""
    words = _cell_text(text).casefold()
    if not words:
        return None
    if "звичайн" in words:
        return STYLE_REGULAR
    if "змін" in words or "наказ" in words:
        return STYLE_CHANGES
    raise ValueError(text)


def _load(path):
    """Книга без відкритого файлу: openpyxl, якому дали шлях, тримає файл до
    збирання сміття, і Windows тоді не дає його замінити. data_only - значення
    замість формул (аркуші prev/actual - знімки обліку)."""
    with open(path, "rb") as handle:
        return load_workbook(handle, data_only=True)


def _pib_and_style_columns(sheet):
    if sheet is None:
        return None
    header = [cell.value for cell in sheet[1]]
    if "ПІБ" not in header or STYLE_COLUMN not in header:
        return None
    return header.index("ПІБ") + 1, header.index(STYLE_COLUMN) + 1


def read_saved_styles(changes_path):
    """{normalize_name(ПІБ): стиль} - вибране вручну в колонці «Стиль» аркуша
    «changes» changes_MM_ОБЛІК.xlsx (усе, крім "(автоматично)"); файлу, аркуша
    чи колонки немає - {}. Незрозумілий текст - жовте попередження, для цієї
    людини - автоматично."""
    if not changes_path or not os.path.isfile(changes_path):
        return {}
    sheet = find_worksheet(_load(changes_path), CHANGES_SHEET)
    columns = _pib_and_style_columns(sheet)
    if columns is None:
        return {}
    pib_column, style_column = columns
    saved = {}
    for row in range(2, sheet.max_row + 1):
        pib = _cell_text(sheet.cell(row=row, column=pib_column).value)
        raw_style = sheet.cell(row=row, column=style_column).value
        if not pib or AUTO_MARK in _cell_text(raw_style):
            continue
        try:
            style = style_from_text(raw_style)
        except ValueError:
            print_yellow(
                f"⚠ {changes_path}: для {pib} у колонці «{STYLE_COLUMN}» - «{_cell_text(raw_style)}», а треба «"
                f"{STYLE_LABELS[STYLE_REGULAR]}» чи «{STYLE_LABELS[STYLE_CHANGES]}» - береться автоматично."
            )
            continue
        if style is not None:
            saved[normalize_name(pib)] = style
    return saved


def write_styles(changes_path, candidates, overrides):
    """Вписує в колонку «Стиль» аркуша «changes» changes_MM_ОБЛІК.xlsx стиль кожної людини зі
    змінами в 100/50/30 ("... (автоматично)" чи "... (вибрано)"), решті -
    порожньо; список вибору в клітинках і пояснення в примітці до заголовка.
    Файл відкрито в Excel - жовте попередження (у цьому рапорті вибір однаково діє)."""
    if not changes_path or not os.path.isfile(changes_path):
        return
    workbook = _load(changes_path)
    sheet = find_worksheet(workbook, CHANGES_SHEET)
    columns = _pib_and_style_columns(sheet)
    if columns is None:
        return
    pib_column, style_column = columns
    by_pib = {normalize_name(candidate["ПІБ"]): candidate for candidate in candidates}
    for row in range(2, sheet.max_row + 1):
        pib = normalize_name(_cell_text(sheet.cell(row=row, column=pib_column).value))
        if not pib:
            continue
        cell = sheet.cell(row=row, column=style_column)
        candidate = by_pib.get(pib)
        if candidate is None:
            cell.value = None
            continue
        style = overrides.get(pib, candidate["auto"])
        cell.value = f"{STYLE_LABELS[style]} {CHOSEN_MARK if pib in overrides else AUTO_MARK}"
        cell.alignment = _CENTER
    sheet.cell(row=1, column=style_column).comment = Comment(_COLUMN_NOTE, "Генератор", width=420, height=160)
    choices = DataValidation(
        type="list", formula1=f'"{STYLE_LABELS[STYLE_REGULAR]},{STYLE_LABELS[STYLE_CHANGES]}"',
        allow_blank=True, showErrorMessage=False,
    )
    letter = sheet.cell(row=1, column=style_column).column_letter
    choices.add(f"{letter}2:{letter}{max(sheet.max_row, 2)}")
    sheet.add_data_validation(choices)

    directory = os.path.dirname(os.path.abspath(changes_path))
    handle, temp_path = tempfile.mkstemp(prefix=".~", suffix=".xlsx", dir=directory)
    os.close(handle)
    try:
        workbook.save(temp_path)
        os.replace(temp_path, changes_path)
    except PermissionError:
        print_yellow(f"⚠ {changes_path} відкрито в Excel - стиль у колонку «{STYLE_COLUMN}» не записано "
                     "(у цьому рапорті вибір однаково діє).")
    finally:
        if os.path.exists(temp_path):
            os.remove(temp_path)


def _summary(label, candidates, overrides, changes_path):
    styles = [overrides.get(normalize_name(candidate["ПІБ"]), candidate["auto"]) for candidate in candidates]
    changed_by_user = sum(1 for candidate in candidates if normalize_name(candidate["ПІБ"]) in overrides)
    return (
        f"Зміни за {label}: {STYLE_LABELS[STYLE_REGULAR].lower()} - {styles.count(STYLE_REGULAR)}, "
        f"{STYLE_LABELS[STYLE_CHANGES].lower()} - {styles.count(STYLE_CHANGES)}"
        + (f" (з них вибрано вручну - {changed_by_user})" if changed_by_user else "")
        + (f". Колонка «{STYLE_COLUMN}» - аркуш «{CHANGES_SHEET}» у {changes_path}." if changes_path else ".")
    )


def choose_styles(label, candidates, overrides):
    """Список людей місяця прямо в консолі: позначені - "як у звичайному
    рапорті", решта - "зміни до наказу"; спершу позначено поточний вибір
    (збережений чи автоматичний). Повертає нові overrides - лише ті люди, чий
    стиль відрізняється від автоматичного."""
    current = {
        normalize_name(candidate["ПІБ"]): overrides.get(normalize_name(candidate["ПІБ"]), candidate["auto"])
        for candidate in candidates
    }
    chosen = CheckboxPrompt(
        message=f"Стиль змін за {label}: позначте, кого оформити «як у звичайному рапорті» (решта - «зміни до наказу»):",
        choices=[
            {
                "name": f"{candidate['ПІБ']} - було: {candidate['prev']}; стало: {candidate['actual']} "
                        f"(автоматично - {_AUTO_SHORT[candidate['auto']]})",
                "value": normalize_name(candidate["ПІБ"]),
                "enabled": current[normalize_name(candidate["ПІБ"])] == STYLE_REGULAR,
            }
            for candidate in candidates
        ],
        instruction="(пробіл - позначити/зняти, Enter - готово)",
    ).execute()
    regular = set(chosen or [])
    new_overrides = {}
    for candidate in candidates:
        pib = normalize_name(candidate["ПІБ"])
        style = STYLE_REGULAR if pib in regular else STYLE_CHANGES
        if style != candidate["auto"]:
            new_overrides[pib] = style
    return new_overrides


CHANGE_NONE = "no"
CHANGE_IN_FILE = "file"
CHANGE_IN_LIST = "list"


def _ask_change_mode(label, changes_path):
    """"Змінити стиль змін за ...?": Ні / у файлі changes_MM (колонка «Стиль»
    навпроти ПІБ - зручно, коли людей багато: поряд видно, що на що
    змінилось) / тут, списком (зручно, коли людей кілька)."""
    choices = [{"name": "Ні", "value": CHANGE_NONE}]
    if changes_path and os.path.isfile(changes_path):
        choices.append({
            "name": f"Так - у файлі {os.path.basename(changes_path)} (аркуш «{CHANGES_SHEET}», колонка «{STYLE_COLUMN}» навпроти ПІБ)",
            "value": CHANGE_IN_FILE,
        })
    choices.append({"name": "Так - тут, списком", "value": CHANGE_IN_LIST})
    return ListPrompt(message=f"Змінити стиль змін за {label}?", choices=choices, default=CHANGE_NONE).execute()


def _wait_for_enter(message):
    input(message)


def choose_styles_in_file(changes_path, candidates):
    """Відкриває changes_MM_ОБЛІК.xlsx (у колонці «Стиль» уже стоїть поточний
    вибір), чекає, поки користувач обере стиль зі списку в клітинках, збереже й
    закриє файл і натисне Enter, - і повертає вибране там (лише люди зі змінами)."""
    open_file(changes_path)
    _wait_for_enter(
        f"У файлі {os.path.basename(changes_path)}, що відкрився, на аркуші «{CHANGES_SHEET}» у колонці «{STYLE_COLUMN}» "
        "(одразу після ПІБ) оберіть "
        "стиль зі списку, збережіть і закрийте файл, тоді натисніть тут Enter... "
    )
    in_changes = {normalize_name(candidate["ПІБ"]) for candidate in candidates}
    return {pib: style for pib, style in read_saved_styles(changes_path).items() if pib in in_changes}


def apply_change_styles(changes_file_pairs):
    """Для кожного попереднього місяця (той самий відбір, що й у рапорті -
    describe_eligible_changes_months, найближчий першим): записує поточний
    стиль кожної людини в колонку «Стиль» changes_MM_ОБЛІК.xlsx, друкує, скільки
    людей у якому стилі, і питає "Змінити стиль змін за ...?" (_ask_change_mode).
    Вибране - у файлі (choose_styles_in_file) чи списком (choose_styles) - одразу
    діє в цьому ж запуску й записується в колонку. Вибране раніше -
    pair["saved_change_styles"] (sync.changes_folder.prepare_changes_files
    прочитав його з changes_MM_ОБЛІК.xlsx до перестворення). Підсумок - у
    pair["change_styles"] ({normalize_name(ПІБ): стиль} -
    content.report_changes.build_changes_entries бере його звідти). Місяць без
    змін у пунктах 100/50/30 - рядок про це, без питання."""
    for pair, label in describe_eligible_changes_months(changes_file_pairs):
        changes_path = pair.get("changes_path")
        candidates = change_style_candidates(pair["prev_path"], pair["actual_path"])
        in_changes = {normalize_name(candidate["ПІБ"]) for candidate in candidates}
        overrides = {pib: style for pib, style in (pair.get("saved_change_styles") or {}).items() if pib in in_changes}
        if candidates:
            write_styles(changes_path, candidates, overrides)
            print_green(_summary(label, candidates, overrides, changes_path))
            mode = _ask_change_mode(label, changes_path)
            if mode in (CHANGE_IN_FILE, CHANGE_IN_LIST):
                if mode == CHANGE_IN_FILE:
                    overrides = choose_styles_in_file(changes_path, candidates)
                else:
                    overrides = choose_styles(label, candidates, overrides)
                write_styles(changes_path, candidates, overrides)
                print_green(_summary(label, candidates, overrides, changes_path))
        else:
            print_green(f"Зміни за {label}: у пунктах 100/50/30 змін немає - стиль обирати не треба.")
        pair["change_styles"] = overrides
