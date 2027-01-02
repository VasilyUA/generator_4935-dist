import difflib
import functools
import re
import unicodedata
from collections import Counter
from copy import copy
from datetime import date, datetime, timedelta

from openpyxl.formatting.formatting import ConditionalFormatting
from openpyxl.styles import PatternFill
from openpyxl.utils import column_index_from_string, get_column_letter
from openpyxl.utils.exceptions import InvalidFileException
from openpyxl.worksheet.cell_range import CellRange, MultiCellRange

from constants import (
    AFTER_HOURS_ARRIVAL_STATUS,
    DEFAULT_STATUS,
    LABEL_COLUMN_NAMES,
    LEAVE_STATUSES,
    MINIMUM_ON_30_ABSENT_STATUS,
    MINIMUM_ON_30_CATEGORY,
    MINIMUM_ON_30_EXCLUDED_NAMES,
    PAYMENT_DUTY_CATEGORIES,
    PAYMENT_NOT_PAID_STATUS,
    PAYMENT_POSITION_REQUIRED_VALUES,
    PAYMENT_STATUS_CONVERSIONS,
    PAYMENT_STATUS_FALLBACKS,
    PAYMENT_STATUS_OVERRIDES,
    PAYMENT_STATUS_PRIORITY,
    PERSONEL_LIST_SHEET_NAME,
    PIB_COLUMN_NAME,
    STATUS_COLORS,
    STATUS_CONFLICT_OVERRIDES,
    STATUS_CONFLICT_PAID_BY_DEFAULT,
    STATUS_CONFLICT_PRIORITY_EXEMPT,
    SUBDIVISION_MINIMUM_ON_30,
    TASK_COLUMN_NAME,
    VLK_STATUS,
)
from content.excel_compat import load_workbook, save_workbook
from content.oblik_layout import apply_oblik_layout, column_by_header
from content.status_names import to_code, to_display


def solid_fill(color):
    return PatternFill(start_color=color, end_color=color, fill_type="solid")


def _color_key(status):
    return " ".join(status.split()).upper() if isinstance(status, str) else status


# STATUS_COLORS без урахування регістру й зайвих пробілів: статус, вписаний
# вручну інакше, - того самого кольору. Реальний випадок: "ПОЛОН" у
# resources/ОБЛІК.xlsx; поки полон для виплат ставав спільним "100_БЗ", колір
# давала заміна, а тепер "ПОЛОН" лишався б без кольору.
_STATUS_COLORS_BY_KEY = {_color_key(status): color for status, color in STATUS_COLORS.items()}


@functools.cache
def _fill_for_status(status):
    """PatternFill кольору статусу (STATUS_COLORS, без урахування регістру) або
    None, якщо для статусу кольору немає (тоді клітинка лишається без заливки
    - це не помилка)."""
    color = _STATUS_COLORS_BY_KEY.get(_color_key(status))
    return solid_fill(color) if color else None


def _paint(cell, status):
    """Заливає клітинку кольором статусу; статус без кольору лишає її як є."""
    fill = _fill_for_status(status)
    if fill:
        cell.fill = fill


# Апостроф - будь-яке його написання; усередині слова разом із пробілами
# після нього ("В' ячеслав").
_APOSTROPHES = "'’ʼ`‘"
_APOSTROPHE_IN_WORD_RE = re.compile(rf"(?<=[^\W\d_])[{_APOSTROPHES}]\s*(?=[^\W\d_])")
_APOSTROPHE_RE = re.compile(rf"[{_APOSTROPHES}]")


def _single_symbol_letters(name):
    """Літери на кшталт "й" і "ї" можуть бути записані двома символами (основа
    й знак над нею): на вигляд те саме, а для порівняння це інший текст.
    Реальний випадок: ПІБ у журналі обліку БП так не збігалось з Табелем."""
    return unicodedata.normalize("NFC", name)


def normalize_name(name):
    """Нормалізує ПІБ для зіставлення рапорту з ОБЛІК.xlsx: пробіли, регістр,
    апостроф, запис літер (_single_symbol_letters). Це власна копія логіки
    generator_br_and_report_for_money
    (content/money_report_helpers.py, checker_accounting/checker.py) - проєкти
    не імпортують один одного. Апостроф (будь-якого виду, з пробілом після
    нього чи без, є він чи немає) для зіставлення не важить: в ОБЛІК було
    "В’ячеслав", у book61 "Вячеслав", і людину не зіставляло зовсім, тож і
    розбіжності ніде не було видно. Що написання різне, звіти показують
    окремо (spelled_differently)."""
    if not isinstance(name, str):
        return ""
    cleaned = _APOSTROPHE_RE.sub("", _APOSTROPHE_IN_WORD_RE.sub("", _single_symbol_letters(name).strip()))
    return " ".join(cleaned.split()).upper()


def spelled_differently(name_a, name_b):
    """Чи різні по суті два написання ПІБ однієї людини: не пробілами,
    регістром чи видом апострофа ("'" / "’"), а напр. є апостроф чи немає -
    звіти мають це показувати. Якщо з одного боку не рядок (напр. напис "Не
    знайдено в ОБЛІК.xlsx"), різні, коли різні самі значення."""
    if not (isinstance(name_a, str) and isinstance(name_b, str)):
        return name_a != name_b

    def spelling(name):
        unified = re.sub(rf"\s*[{_APOSTROPHES}]\s*", "'", _single_symbol_letters(name))
        return " ".join(unified.split()).upper()

    return spelling(name_a) != spelling(name_b)


PIB_PART_NAMES = ("прізвище", "ім'я", "по батькові")


def pib_parts(name):
    """[прізвище, ім'я, по батькові] - частини ПІБ, як їх написано (у порядку
    PIB_PART_NAMES); по батькові - всі слова після імені ("Перший огли").
    Пробіл біля апострофа ("В' ячеслав") слова не ділить. None - слів менше
    трьох, тож котра частина де - не відомо."""
    if not isinstance(name, str):
        return None
    words = re.sub(rf"\s*([{_APOSTROPHES}])\s*", r"\1", _single_symbol_letters(name)).split()
    return [words[0], words[1], " ".join(words[2:])] if len(words) >= 3 else None


_EXTERNAL_REFERENCE_RE = re.compile(r"\[\d+\]")


def _strip_external_links(wb):
    """У resources/ОБЛІК.xlsx лишилось "осиротіле" зовнішнє посилання - залишок
    давно видаленої перевірки даних чи формули, що вказувала на старий файл
    resources/information_unit/*.xlsx. Ним ніщо в книзі не користується, але
    openpyxl не вміє правильно його перезберегти (зв'язок r:id лишається
    "rId1", а запис у externalLink1.xml.rels губиться), і Excel щоразу
    повідомляв про пошкоджений вміст згенерованого файлу ("Знайдено проблему
    з вмістом... Відновлені записи"). Тому перед збереженням посилання
    просто прибирається. Разом із ним ідуть імена, що на нього посилаються
    ([1]СЛОВНИК!...): без зв'язку такі імена Excel теж вважає пошкодженням."""
    wb._external_links = []
    for names in (wb.defined_names, *(ws.defined_names for ws in wb.worksheets)):
        for name in [name for name, defined in names.items() if _EXTERNAL_REFERENCE_RE.search(defined.value or "")]:
            del names[name]


# Після вставки колонки (Timesheet.insert_column) - на колонку праворуч те,
# що лежить з неї, і на колонку ширше те, що її перетинає. Далі за останню
# колонку аркуша Excel (XFD) не можна: реальний resources/ОБЛІК.xlsx має запис
# ширини "до кінця аркуша", і зсунутий за межу він робив би файл пошкодженим.
_MAX_COLUMN = 16384


def _shift_range(cells, col_idx):
    """CellRange cells - на місці."""
    if cells.min_col >= col_idx:
        cells.min_col = min(cells.min_col + 1, _MAX_COLUMN)
    if cells.max_col >= col_idx:
        cells.max_col = min(cells.max_col + 1, _MAX_COLUMN)
    return cells


def _shifted_ranges(ranges, col_idx):
    return MultiCellRange([_shift_range(CellRange(cells.coord), col_idx) for cells in ranges.ranges])


def _shift_column_widths(ws, col_idx):
    """Ширини колонок (запис може охоплювати кілька колонок, min..max)."""
    dimensions = []
    for key, dimension in ws.column_dimensions.items():
        first = dimension.min or column_index_from_string(key)
        last = dimension.max or first
        if last >= col_idx:
            first = min(first + (first >= col_idx), _MAX_COLUMN)
            dimension.index, dimension.min, dimension.max = get_column_letter(first), first, min(last + 1, _MAX_COLUMN)
        dimensions.append(dimension)
    ws.column_dimensions.clear()
    for dimension in dimensions:
        ws.column_dimensions[dimension.index] = dimension


def _shrunk_range(cells, col_idx):
    """CellRange cells після видалення колонки col_idx або None, якщо весь
    діапазон - лише ця колонка."""
    if cells.min_col == cells.max_col == col_idx:
        return None
    min_col, max_col = cells.min_col - (cells.min_col > col_idx), cells.max_col - (cells.max_col >= col_idx)
    return CellRange(min_col=min_col, max_col=max_col, min_row=cells.min_row, max_row=cells.max_row)


def _shrunk_ranges(ranges, col_idx):
    shrunk = (_shrunk_range(cells, col_idx) for cells in ranges.ranges)
    return MultiCellRange([cells for cells in shrunk if cells is not None])


def _shrink_column_widths(ws, col_idx):
    dimensions = []
    for key, dimension in ws.column_dimensions.items():
        first = dimension.min or column_index_from_string(key)
        last = dimension.max or first
        if first == last == col_idx:
            continue
        first, last = first - (first > col_idx), last - (last >= col_idx)
        dimension.index, dimension.min, dimension.max = get_column_letter(first), first, last
        dimensions.append(dimension)
    ws.column_dimensions.clear()
    for dimension in dimensions:
        ws.column_dimensions[dimension.index] = dimension


def _shift_auto_filter(auto_filter, col_idx):
    """Діапазон автофільтра й номери його колонок з умовами (відносно першої
    колонки діапазону)."""
    if not auto_filter.ref:
        return
    cells = CellRange(auto_filter.ref)
    if cells.min_col < col_idx <= cells.max_col:
        for column in auto_filter.filterColumn:
            if column.colId >= col_idx - cells.min_col:
                column.colId += 1
    auto_filter.ref = _shift_range(cells, col_idx).coord


class Timesheet:
    """Робоча книга ОБЛІК.xlsx (аркуш "Табель"). З неї читається лише
    структура заголовка: колонки-дати й іменовані колонки (за назвою, а не за
    позицією). Сама книга (wb/ws) лишається відкритою: apply_events редагує
    клітинки напряму, а save зберігає ту саму книгу, тож об'єднані клітинки
    й решта аркушів зберігаються самі собою (на відміну від
    checker_accounting/checker.py, який будує нову книгу й копіює стилі
    вручну). Вигляд аркуша для роботи й друку задає apply_oblik_layout."""

    def __init__(self, file_path, sheet_name):
        self.file_path = file_path
        # Файл для перевірок користувач обирає діалогом (index.py), і буває,
        # що обрано книгу без аркуша "Табель" (напр. відомість) - тоді
        # зрозуміле повідомлення замість KeyError на весь скрипт.
        try:
            self.wb = load_workbook(file_path)
        except InvalidFileException as e:
            raise ValueError(f"Файл {file_path} - не книга Excel (.xlsx/.xlsm).") from e
        if sheet_name not in self.wb.sheetnames:
            raise ValueError(f"У файлі {file_path} немає аркуша '{sheet_name}' - оберіть файл ОБЛІК.")
        self.ws = self.wb[sheet_name]
        # {(row_idx, дата): статус}, який apply_payment_values замінив числом
        # (ППД -> 10). Число - лише вид оплати, тож звіти й повідомлення
        # командирам показують цей статус (рішення користувача). У збереженому
        # файлі його немає: для звірки з addons він обчислюється наново
        # (generators/check_addon_mismatches.py).
        self.statuses_behind_numbers = {}
        # Те саме для тексту-категорії: 10_МЕД - це і ШП, і ЛМР, і ВЛК, а
        # звірці з addons треба знати, що саме. Звіти показують категорію.
        self.statuses_behind_categories = {}
        # {(row_idx, дата)}: AFTER_HOURS_ARRIVAL_STATUS цього дня дав рапорт
        # (людина прибула "після 17.00"), а не книги addons. У збереженому файлі
        # цього теж немає, тож для звірки обчислюється разом зі статусами вище.
        self.after_hours_arrivals = set()
        # {(row_idx, дата)}: у ці дні в ОБЛІК вписано НеВип (apply_events). Це не
        # статус людини, а позначка виплат: її ставить mark_not_paid.
        self.not_paid = set()

        header = [self.ws.cell(row=1, column=c).value for c in range(1, self.ws.max_column + 1)]

        self.label_columns = {
            value.strip().upper(): idx
            for idx, value in enumerate(header, start=1)
            if isinstance(value, str) and value.strip().upper() in LABEL_COLUMN_NAMES
        }
        if PIB_COLUMN_NAME not in self.label_columns:
            raise ValueError(f"У файлі {file_path} не знайдено колонку '{PIB_COLUMN_NAME}' у заголовку.")

        self.date_columns = sorted(
            (
                (idx, value.date() if isinstance(value, datetime) else value)
                for idx, value in enumerate(header, start=1)
                if isinstance(value, date)
            ),
            key=lambda pair: pair[1],
        )
        if not self.date_columns:
            raise ValueError(f"У файлі {file_path} не знайдено жодної колонки-дати в заголовку.")
        # Статус, який користувач перейменував (аркуш "Статуси" книги
        # налаштувань), - у клітинках його назва, а правила програми знають його
        # за кодом: далі вся робота йде з кодами, а save пише назви назад.
        self._convert_statuses(to_code)

    def _status_cells(self):
        for row_idx in range(2, self.ws.max_row + 1):
            for col_idx, _date_value in self.date_columns:
                cell = self.ws.cell(row=row_idx, column=col_idx)
                if isinstance(cell.value, str):
                    yield cell

    def _convert_statuses(self, convert):
        """Перетворює статуси в клітинках-датах (convert - to_code чи
        to_display). Повертає [(клітинка, колишнє значення)] - змінені."""
        changed = []
        for cell in self._status_cells():
            converted = convert(cell.value)
            if converted != cell.value:
                changed.append((cell, cell.value))
                cell.value = converted
        return changed

    def person_rows(self):
        """{normalize_name(ПІБ): row_idx} - рядок з порожнім ПІБ пропускається."""
        pib_col = self.label_columns[PIB_COLUMN_NAME]
        rows = {}
        for row_idx in range(2, self.ws.max_row + 1):
            pib_raw = self.ws.cell(row=row_idx, column=pib_col).value
            if pib_raw:
                rows[normalize_name(pib_raw)] = row_idx
        return rows

    def insert_column(self, col_idx):
        """Вставляє порожню колонку col_idx. Колонки з col_idx зсуваються
        праворуч разом з усім, чого openpyxl сам не зсуває (об'єднані клітинки,
        ширини колонок, умовне форматування, перевірка даних, автофільтр,
        посилання), а колонки-дати й іменовані колонки табеля - разом з ними."""
        ws = self.ws
        ws.insert_cols(col_idx)
        for merged in ws.merged_cells.ranges:
            _shift_range(merged, col_idx)
        # Діапазони змінились - множина будується наново.
        ws.merged_cells.ranges = set(ws.merged_cells.ranges)
        _shift_column_widths(ws, col_idx)
        formatting = ws.conditional_formatting
        for rules_range in list(formatting):
            rules = formatting._cf_rules.pop(rules_range)
            formatting._cf_rules[ConditionalFormatting(sqref=_shifted_ranges(rules_range.sqref, col_idx))] = rules
        for validation in ws.data_validations.dataValidation:
            validation.sqref = _shifted_ranges(validation.sqref, col_idx)
        _shift_auto_filter(ws.auto_filter, col_idx)
        for row in ws.iter_rows(min_col=col_idx + 1):
            for cell in row:
                if cell.hyperlink is not None:
                    cell.hyperlink.ref = cell.coordinate
        self.date_columns = [(index + (index >= col_idx), day) for index, day in self.date_columns]
        self.label_columns = {name: index + (index >= col_idx) for name, index in self.label_columns.items()}

    def delete_column(self, col_idx):
        """Протилежне insert_column: колонка col_idx зникає, а все, що правіше,
        зсувається ліворуч. Умови автофільтра скидаються."""
        ws = self.ws
        merged = [_shrunk_range(CellRange(cells.coord), col_idx) for cells in ws.merged_cells.ranges]
        for cells in list(ws.merged_cells.ranges):
            ws.unmerge_cells(cells.coord)
        ws.delete_cols(col_idx)
        for cells in merged:
            if cells is not None and cells.size["rows"] * cells.size["columns"] > 1:
                ws.merge_cells(cells.coord)
        _shrink_column_widths(ws, col_idx)
        formatting = ws.conditional_formatting
        for rules_range in list(formatting):
            rules = formatting._cf_rules.pop(rules_range)
            ranges = _shrunk_ranges(rules_range.sqref, col_idx)
            if ranges.ranges:
                formatting._cf_rules[ConditionalFormatting(sqref=ranges)] = rules
        for validation in list(ws.data_validations.dataValidation):
            validation.sqref = _shrunk_ranges(validation.sqref, col_idx)
            if not validation.sqref.ranges:
                ws.data_validations.dataValidation.remove(validation)
        if ws.auto_filter.ref:
            cells = _shrunk_range(CellRange(ws.auto_filter.ref), col_idx)
            ws.auto_filter.ref = cells.coord if cells is not None else None
            ws.auto_filter.filterColumn = []
        for row in ws.iter_rows(min_col=col_idx):
            for cell in row:
                if cell.hyperlink is not None:
                    cell.hyperlink.ref = cell.coordinate
        self.date_columns = [(index - (index > col_idx), day) for index, day in self.date_columns if index != col_idx]
        self.label_columns = {name: index - (index > col_idx) for name, index in self.label_columns.items()
                              if index != col_idx}

    def set_days(self, days):
        """Заголовок з датами days замість наявних (новий місяць): зайві колонки
        з кінця видаляються, відсутні додаються після останньої. Клітинки під
        датами не чіпає - їх пише викликач (write_status)."""
        columns = sorted(col_idx for col_idx, _day in self.date_columns)
        while len(columns) > len(days):
            self.delete_column(columns.pop())
        while len(columns) < len(days):
            new_col = columns[-1] + 1
            self.insert_column(new_col)
            self.ws.cell(row=1, column=new_col)._style = copy(self.ws.cell(row=1, column=new_col - 1)._style)
            columns.append(new_col)
        for col_idx, day in zip(columns, days):
            self.ws.cell(row=1, column=col_idx, value=datetime(day.year, day.month, day.day))
        self.date_columns = list(zip(columns, days))

    def write_status(self, row_idx, col_idx, status):
        """Статус (None - порожньо) з його кольором, без колишньої заливки."""
        cell = self.ws.cell(row=row_idx, column=col_idx)
        cell.value = status
        cell.fill = PatternFill()
        _paint(cell, status)

    def save(self, output_path):
        apply_oblik_layout(self)
        _strip_external_links(self.wb)
        # У файл - назви перейменованих статусів, у пам'яті лишаються коди
        # (після збереження табель ще звіряється й перевіряється).
        changed = self._convert_statuses(to_display)
        try:
            save_workbook(self.wb, output_path)
        finally:
            for cell, code in changed:
                cell.value = code


def split_not_paid(value):
    """Клітинка ОБЛІК з позначкою "не виплачувати": "НеВип" - (None, True),
    "ППД НеВип" - ("ППД", True), будь-що інше - (value, False)."""
    if isinstance(value, str):
        words = value.split()
        names = {PAYMENT_NOT_PAID_STATUS.casefold(), to_display(PAYMENT_NOT_PAID_STATUS).casefold()}
        if words and words[-1].casefold() in names:
            status = " ".join(words[:-1])
            return to_code(status) if status else None, True
    return value, False


def mark_not_paid(timesheet):
    """НеВип, вписаний в ОБЛІК (timesheet.not_paid), - у клітинки ОБЛІК для
    виплат і Відомості, уже після apply_payment_values; статус за колишнім
    значенням лишається в statuses_behind_*."""
    if not timesheet.not_paid:
        return
    columns = {day: col_idx for col_idx, day in timesheet.date_columns}
    days = [day for _col_idx, day in timesheet.date_columns]
    marked = set(timesheet.not_paid)
    # Не платити з першого ж дня місяця - значить і за день напередодні, якщо за
    # нього стоїть така сама виплата (ВПСЗ чи ВП - не виплата, лишається).
    paid = {str(value).strip().casefold() for value in PAYMENT_POSITION_REQUIRED_VALUES}
    marked |= {(row_idx, days[0]) for row_idx, day in timesheet.not_paid
               if day in days[1:2]
               and str(timesheet.ws.cell(row=row_idx, column=columns[days[0]]).value).strip().casefold() in paid}
    for row_idx, day in marked:
        cell = timesheet.ws.cell(row=row_idx, column=columns[day])
        if isinstance(cell.value, str) and cell.value != PAYMENT_NOT_PAID_STATUS:
            timesheet.statuses_behind_categories.setdefault((row_idx, day), cell.value)
        cell.value = PAYMENT_NOT_PAID_STATUS
        _paint(cell, PAYMENT_NOT_PAID_STATUS)


def export_for_money_project(source_path, target_path, target_sheet_name):
    """Готує вже згенерований "ОБЛІК для виплат" (source_path) для сусіднього
    проєкту generator_br_and_report_for_money. Книга завантажується окремо, тож source_path не
    змінюється, а аркуш "Табель" перейменовується на target_sheet_name -
    constants.MONEY_PROJECT_SHEET_NAME, назву поточного місяця (напр.
    "СЕРПЕНЬ"), яку шукає той проєкт (інакше він бере запасний аркуш і читає
    не ті дані). Колонки (ПІДРОЗДІЛ/ПОСАДА/ЗВАННЯ/ПІБ, дати, ПІДСТАВИ/ДАТА В
    СТАТУС СПЕЦКОНТИНГЕНТУ) вже такі, як чекає той проєкт, тож перетворювати
    дані не треба."""
    wb = load_workbook(source_path)
    wb[PERSONEL_LIST_SHEET_NAME].title = target_sheet_name
    _strip_external_links(wb)
    save_workbook(wb, target_path)


# Поріг схожості (difflib.SequenceMatcher.ratio) для _typo_match, перевірений
# на реальному resources/ОБЛІК.xlsx (300+ ПІБ): справжня описка (переставлені
# літери в прізвищі, ratio ~0.96) дає рівно один збіг, а вигадане відсутнє ПІБ
# - жодного. Поріг достатньо високий, щоб не підказати іншу людину.
_TYPO_HINT_SIMILARITY_CUTOFF = 0.8


def _typo_match(timesheet, person_rows, pib_col, normalized):
    """(candidate_normalized, candidate_pib_raw), якщо в Табелі є рівно одне ПІБ,
    дуже схоже на normalized (difflib, поріг _TYPO_HINT_SIMILARITY_CUTOFF), але
    не тотожне. Зазвичай це описка в рапорті (напр. переставлені літери в
    прізвищі). apply_events застосовує подію до цього кандидата автоматично
    (рішення користувача), а не лише підказує. На відміну від
    _candidate_roster_person у payment_mismatch_checker, тут описка може бути
    й у прізвищі, тож "перші два слова" не підходять. (None, None) - збігів
    немає чи їх кілька: краще нічого не застосувати, ніж застосувати не до
    тієї людини.

    Прізвище (перше слово) має окремо пройти той самий поріг. Реальна помилка:
    дві різні людини з однаковими ім'ям і по батькові, але різними прізвищами
    (тест test_apply_events_does_not_auto_apply_when_similar_pib_has_a_different_surname)
    - спільна довга частина давала ratio усього ПІБ 0.89, вище за поріг, хоча
    прізвища зовсім різні (ratio ~0.5, а справжня описка - 0.9 і вище, напр.
    "ЧОТИРНАЦДЯТИЙ"/"ЧОТИРНАДЦЯТИЙ" - 0.92). Тоді це не описка, а інша
    людина."""
    matches = difflib.get_close_matches(normalized, person_rows.keys(), n=2, cutoff=_TYPO_HINT_SIMILARITY_CUTOFF)
    if len(matches) != 1:
        return None, None
    candidate_normalized = matches[0]
    target_surname = normalized.split(" ", 1)[0]
    candidate_surname = candidate_normalized.split(" ", 1)[0]
    surname_ratio = difflib.SequenceMatcher(None, target_surname, candidate_surname).ratio()
    if surname_ratio < _TYPO_HINT_SIMILARITY_CUTOFF:
        return None, None
    candidate_pib_raw = timesheet.ws.cell(row=person_rows[candidate_normalized], column=pib_col).value
    return candidate_normalized, candidate_pib_raw


def _automatic_conflict_winner(status_a, status_b):
    """Хто переможе, коли на одну дату два різні статуси, а готової пари в
    STATUS_CONFLICT_OVERRIDES немає: статус, що оплачується за замовчуванням
    (STATUS_CONFLICT_PAID_BY_DEFAULT), перемагає той, що ні. Реальний випадок:
    ВЛК почалося під час ВПСЗ - за ВЛК належить виплата, тож "ВЛК" перемагає
    "ВПСЗ".

    None (суперечність іде на ручну перевірку), якщо будь-який зі статусів - у
    STATUS_CONFLICT_PRIORITY_EXEMPT (адміністративний, дисциплінарний чи
    остаточний статус, для якого "хто оплачується" не має сенсу), або обидва
    оплачуються (напр. "ШП" і "ВЛК" - занадто неоднозначно), або жоден."""
    if status_a in STATUS_CONFLICT_PRIORITY_EXEMPT or status_b in STATUS_CONFLICT_PRIORITY_EXEMPT:
        return None
    a_paid = status_a in STATUS_CONFLICT_PAID_BY_DEFAULT
    b_paid = status_b in STATUS_CONFLICT_PAID_BY_DEFAULT
    if a_paid == b_paid:
        return None
    return status_a if a_paid else status_b


def _later_change_same_day(previous, event):
    """Пізніший рапорт подає зміну того самого дня, яка сталася вже після
    попереднього рапорту: попередній рапорт - за сам цей день, а пізніший -
    за один з наступних (рапорт складається станом на певну годину, тож
    вечірня зміна потрапляє в рапорт наступного дня). Тоді на цей день діє
    пізніша зміна. Реальний випадок 19.12.2026: рапорт 18.12 - людина
    прибула з відрядження 18.12 (РВЗ, удень), рапорт 19.12 - вибула у
    відпустку 18.12 (ВП, увечері) - на 18.12 має бути ВП, без ручної
    перевірки."""
    first, later, day = previous.get("report_date"), event.get("report_date"), event.get("effective_date")
    return first is not None and later is not None and day is not None and first == day < later


# Підзаголовки таблиць рапорту: прибуття - "З відпустки:", "З відрядження:",
# "З СЗЧ :"; вибуття - "У відпустку:", "У відрядження:", "СЗЧ:".
_FROM_HEADING_RE = re.compile(r"^\s*(?:з|із|зі)\s", re.IGNORECASE)
_HEADING_SKIP_WORDS = {"з", "із", "зі", "у", "в", "до", "на", "від"}
_HEADING_STEM = 5


def _heading_stems(heading):
    words = re.findall(r"[^\W\d_]+", str(heading or "").lower())
    return {word[:_HEADING_STEM] for word in words if word not in _HEADING_SKIP_WORDS and len(word) >= 3}


def _returned_the_same_day(previous, event):
    """Той самий рапорт подає людину і у вибутті, і в прибутті з того самого
    (підзаголовки "У відпустку:" і "З відпустки:" - спільне слово) з тією
    самою датою: людина вибула й того ж дня повернулась, тож діє прибуття,
    без ручної перевірки (рішення користувача 24.12.2026; реальний випадок -
    рапорт 23.12.2026: "вибув ... у відпустку за сімейними обставинами" (ВПС)
    і "прибув в район виконання завдань з відпустки за сімейними
    обставинами" (РВЗ), обидва 23.12). Прибуття з іншого ("З відрядження:" і
    "У відпустку:") - уже не відомо, що було раніше: None, ручна перевірка, як
    і була. Повертає подію-прибуття чи None."""
    if previous.get("report_date") is None or previous.get("report_date") != event.get("report_date"):
        return None
    arrivals = [item for item in (previous, event) if _FROM_HEADING_RE.search(str(item.get("heading") or ""))]
    if len(arrivals) != 1:
        return None
    arrival = arrivals[0]
    departure = event if arrival is previous else previous
    return arrival if _heading_stems(arrival.get("heading")) & _heading_stems(departure.get("heading")) else None


def _conflict_reason(previous, event):
    """Запис ручної перевірки про два різні статуси людини на одну дату
    (apply_events): з якого рапорту кожен і який застосовано - останній, event.
    Реальний випадок: "ППД" з рапорту 12.12 і "СЗЧ" з рапорту 13.12 на ту саму
    дату, а текст "суперечливі статуси в рапорті ... (застосовано останній)" не
    казав, що застосовано саме СЗЧ."""
    first_report, last_report = previous.get("report_date"), event.get("report_date")
    if first_report is not None and last_report is not None and first_report != last_report:
        statuses = (f"в рапортах - \"{previous['status']}\" (рапорт {first_report:%d.%m.%Y}) і "
                    f"\"{event['status']}\" (рапорт {last_report:%d.%m.%Y})")
    else:
        report = f" {last_report:%d.%m.%Y}" if last_report is not None else ""
        statuses = f"в рапорті{report} - \"{previous['status']}\" і \"{event['status']}\""
    return (f"\"{event['pib_raw']}\" {event['effective_date']:%d.%m.%Y}: суперечливі статуси {statuses}, "
            f"застосовано \"{event['status']}\" (останній).")


def _restore_leave_over_vlk(timesheet, row_idx, manual_columns):
    """ВЛК між днями відпустки стає відпусткою, яка тривала перед ним: ВЛК під
    час відпустки не оплачується, ці періоди йдуть паралельно (рішення
    користувача). Реальний випадок: рапорт дав ВЛК на один день посеред ВПСЗ, у
    файлі БЧС правильно ВПСЗ, а командиру йшло "статус має бути (ВЛК)". ВЛК,
    вписане вручну (manual_columns), лишається. Якщо відпустка лише з одного боку,
    ВЛК теж лишається: це вже не посеред відпустки."""
    vlk_columns, before = [], None
    for col_idx, _day in timesheet.date_columns:
        status = timesheet.ws.cell(row=row_idx, column=col_idx).value
        if status == VLK_STATUS and col_idx not in manual_columns:
            vlk_columns.append(col_idx)
            continue
        if before in LEAVE_STATUSES and status in LEAVE_STATUSES:
            for vlk_col in vlk_columns:
                _paint(timesheet.ws.cell(row=row_idx, column=vlk_col, value=before), before)
        vlk_columns, before = [], status


# Лікування після поранення (БПШП) і відпустка для лікування після поранення
# (ВПБП): відпустка з тексту рапорту (подія "medical_leave" чи "ВПСЗ") після
# такого статусу - "ВПБП" (рішення користувача 18.12.2026: людина на БПШП,
# рапорт - "потребує відпустки для лікування у зв'язку з хворобою").
WOUND_TREATMENT_STATUSES = ("БПШП", "ВПБП")
WOUND_TREATMENT_LEAVE_STATUS = "ВПБП"
_HEALTH_LEAVE_STATUS = "ВПСЗ"


def _event_status(event, previous_status):
    """Статус події event, якщо напередодні в людини previous_status:
    відпустка для лікування після БПШП/ВПБП - "ВПБП", інакше статус події."""
    medical_leave = event.get("medical_leave") or event["status"] == _HEALTH_LEAVE_STATUS
    if medical_leave and previous_status in WOUND_TREATMENT_STATUSES:
        return WOUND_TREATMENT_LEAVE_STATUS
    return event["status"]


def _status_after_baseline_day(event, baseline_status, baseline_day):
    """Статус з наступного дня після базової колонки (останнього дня минулого
    місяця), якщо його дає подія того дня, інакше None. Сама базова колонка не
    змінюється: той місяць уже закрито.

    - Прибуття "після 17.00", а базовий статус AFTER_HOURS_ARRIVAL_STATUS:
      DEFAULT_STATUS діє з 1-го числа, як і всередині місяця.
    - Подію подав пізніший рапорт ("вибув 31.12 після 17.00" - у рапорті за
      01.01): коли закривали місяць, її ще не було, і без цього людина мала б
      старий статус увесь новий місяць."""
    if event is None or event.get("is_forecast"):
        return None
    evening_arrival = event.get("after_hours") and event["status"] == DEFAULT_STATUS
    if evening_arrival and baseline_status == AFTER_HOURS_ARRIVAL_STATUS:
        return DEFAULT_STATUS
    report_date = event.get("report_date")
    if report_date is None or report_date <= baseline_day:
        return None
    status = _event_status(event, baseline_status)
    return status if status != baseline_status else None


def apply_events(timesheet, events, report_dates):
    """Заповнює колонки-дати аркуша. Для кожної дати з рапортом (за
    зростанням) застосовуються події цієї дати (зміна статусу), а решта людей
    отримує статус з попередньої колонки-дати. Так само й для дат між
    рапортами: подій немає, тож статус просто переноситься.

    Статус, уже вписаний вручну в resources/ОБЛІК.xlsx, має вищий пріоритет,
    ніж подія з рапорту чи перенесений статус (рішення користувача, раніше
    було навпаки). Реальний випадок: людина фактично прибула в пункт постійної
    дислокації, а рапорт пише лише загальне "прибув в район виконання
    завдань", і жоден шаблон тексту цього не впізнав би - користувач знає
    краще. Це відбувається мовчки, без запису в unresolved: людина свідомо
    керує цим значенням. Такий "якір" переноситься на всі наступні колонки,
    доки не трапиться подія з рапорту чи інший вписаний вручну статус.

    Прибуття в район виконання завдань "після 17.00" (подія DEFAULT_STATUS з
    item["after_hours"]) - окремо: сам день стає AFTER_HOURS_ARRIVAL_STATUS,
    якщо вручну не вписано інше, а DEFAULT_STATUS діє з наступного дня (якщо
    на нього немає власної події чи вписаного статусу). Такий день
    запам'ятовується в timesheet.after_hours_arrivals.

    ВЛК між днями відпустки лишається відпусткою (_restore_leave_over_vlk).

    Відпустка для лікування з рапорту після БПШП - "ВПБП" (_event_status).

    PAYMENT_NOT_PAID_STATUS ("НеВип"), вписаний в ОБЛІК, - не статус, а
    позначка виплат (split_not_paid): статус людини рахується, ніби клітинка
    порожня чи в ній лише статус перед позначкою ("ППД НеВип"), тож ОБЛІК по
    стройовій показує, де людина. День запам'ятовується в timesheet.not_paid.
    Позначка тримається, доки не трапиться подія з рапорту чи інший вписаний
    статус.

    Найперша колонка-дата (базовий стан напередодні першого рапорту) не
    змінюється, лише її заливка оновлюється за наявним текстом. Події цього дня
    можуть діяти лише з наступного (_status_after_baseline_day). Дати після
    останнього рапорту самі не заповнюються - жоден рапорт ще не підтвердив
    "без змін", тож порожні колонки там лишаються порожніми. Але вписаний
    вручну статус і там стає якорем і переноситься на наступні порожні
    колонки, до наступного такого статусу чи кінця табеля.

    Повертає [{"reason", ...}] - записи, про які треба знати:
    - ПІБ з рапорту немає в Табелі буквально, але є рівно одне дуже схоже
      написання (_typo_match, зазвичай описка в рапорті): подія однаково
      застосовується до цієї людини (рішення користувача), а запис лише
      повідомляє про це. Справді не застосовується, лише якщо схожих
      написань немає або їх кілька.
    - effective_date не збігається з жодною колонкою-датою (зазвичай описка
      в даті рапорту).
    - На одну людину й дату (можливо, з різних рапортів) прийшли різні
      статуси. Спершу: якщо одна з подій - прогноз (item["is_forecast"], дата
      відпустки лише обчислена як "наступний день" у
      _discharge_vlk_leave_events), перемагає справжня подія, хоч би в якому
      порядку вони йшли, і без запису (прогноз просто не справдився). Інакше,
      якщо пара є в STATUS_CONFLICT_OVERRIDES чи переможця визначає
      _automatic_conflict_winner ("хто оплачується"), застосовується він без
      запису. Інакше, якщо попередній рапорт - за сам цей день, а пізніший -
      за наступний (зміна сталася вже після попереднього рапорту,
      _later_change_same_day), без запису застосовується пізніша. Інакше,
      якщо той самий рапорт подає вибуття кудись і прибуття звідти ж
      (_returned_the_same_day), без запису застосовується прибуття. Інакше
      застосовується останній статус, а запис іде на ручну перевірку.

    Мовчки пропускаються (без запису):
    - effective_date раніша за базову колонку, а статус події той самий, що
      вже стоїть у базовій колонці (напр. "з 21.07 у відпустці", а табель
      починається з 31.07 і там уже ВПСЗ): подія лише підтверджує записане, а
      базова колонка не змінюється. Якщо ж статус інший (зазвичай описка в
      даті, "06.07" замість "06.08"), запис іде на ручну перевірку: сама
      рання дата ще не доказ, лише збіг з базовою колонкою знімає сумнів.
    - effective_date - рівно наступний день після останньої колонки-дати
      (зазвичай 1 число наступного місяця). Рапорт останнього дня місяця
      описує складену подію ("виписаний ... та проходить ВЛК ..., потребує
      відпустки ..." - _discharge_vlk_leave_events), де відпустка лише
      обчислена як "наступний день", а колонок наступного місяця ще немає.
      Перевірити це зараз неможливо, і це не помилка (описка дала б іншу
      дату). Підтвердження прийде з рапортом наступного місяця
      (_confirmed_health_leave_event чи звичайне перенесення статусу)."""
    person_rows = timesheet.person_rows()
    date_col_by_date = {d: idx for idx, d in timesheet.date_columns}
    ordered_dates = [d for _, d in timesheet.date_columns]
    pib_col = timesheet.label_columns[PIB_COLUMN_NAME]

    unresolved = []
    events_by_person_date = {}
    for event in events:
        normalized = normalize_name(event["pib_raw"])
        if normalized not in person_rows:
            candidate_normalized, candidate_pib_raw = _typo_match(timesheet, person_rows, pib_col, normalized)
            if candidate_normalized is None:
                unresolved.append({
                    "reason": f"ПІБ \"{event['pib_raw']}\" з рапорту не знайдено в {timesheet.file_path}.",
                    **event,
                })
                continue
            unresolved.append({
                "reason": (
                    f"ПІБ \"{event['pib_raw']}\" з рапорту не збігається буквально з роcтеровим написанням "
                    f"\"{candidate_pib_raw}\" - схоже на друкарську помилку в рапорті, статус застосовано "
                    "автоматично за схожістю написання (перевірте, чи це справді та сама людина)."
                ),
                **event,
            })
            normalized = candidate_normalized
        else:
            roster_pib_raw = timesheet.ws.cell(row=person_rows[normalized], column=pib_col).value
            if spelled_differently(event["pib_raw"], roster_pib_raw):
                unresolved.append({
                    "reason": (
                        f"ПІБ \"{event['pib_raw']}\" з рапорту написано інакше, ніж у роcтері "
                        f"\"{roster_pib_raw}\" (апостроф) - статус застосовано; перевірте, яке написання правильне."
                    ),
                    **event,
                })
        if event["effective_date"] not in date_col_by_date:
            if event["effective_date"] < ordered_dates[0]:
                baseline_col = timesheet.date_columns[0][0]
                baseline_value = timesheet.ws.cell(row=person_rows[normalized], column=baseline_col).value
                if baseline_value == event["status"]:
                    continue
            elif event["effective_date"] == ordered_dates[-1] + timedelta(days=1):
                continue
            unresolved.append({
                "reason": (
                    f"Дата \"{event['effective_date'].strftime('%d.%m.%Y')}\" для \"{event['pib_raw']}\" "
                    f"відсутня серед колонок-дат {timesheet.file_path}."
                ),
                **event,
            })
            continue

        key = (normalized, event["effective_date"])
        previous = events_by_person_date.get(key)
        if previous is not None and previous["status"] != event["status"]:
            previous_is_forecast = previous.get("is_forecast", False)
            event_is_forecast = event.get("is_forecast", False)
            if previous_is_forecast != event_is_forecast:
                # Прогнозована подія (напр. ВПСЗ "наступного дня" з
                # _discharge_vlk_leave_events, коли дату відпустки лише
                # обчислено як "день після ВЛК") ніколи не перемагає справжню
                # подію на ту саму дату з іншого рапорту - навіть якщо прогноз
                # прийшов пізніше. Реальний випадок: рапорт передбачав
                # відпустку наступного дня після ВЛК, а пізніший рапорт показав,
                # що людина того дня повернулась у ППД, а відпустка почалася на
                # кілька днів пізніше. Без запису на ручну перевірку - прогноз
                # просто не справдився.
                events_by_person_date[key] = event if previous_is_forecast else previous
                continue
            override_status = STATUS_CONFLICT_OVERRIDES.get(frozenset({previous["status"], event["status"]}))
            if override_status is None:
                override_status = _automatic_conflict_winner(previous["status"], event["status"])
            if override_status is not None:
                events_by_person_date[key] = event if event["status"] == override_status else previous
                continue
            if _later_change_same_day(previous, event):
                events_by_person_date[key] = event
                continue
            returned = _returned_the_same_day(previous, event)
            if returned is not None:
                events_by_person_date[key] = returned
                continue
            unresolved.append({"reason": _conflict_reason(previous, event), **event})
        events_by_person_date[key] = event

    if not report_dates:
        return unresolved

    last_report_date = max(report_dates)
    fill_dates = [d for d in ordered_dates if d > ordered_dates[0] and d <= last_report_date]
    # Дати після останнього рапорту самі не заповнюються: жоден рапорт ще не
    # підтвердив для них "без змін". Але статус, уже вписаний там вручну в
    # resources/ОБЛІК.xlsx (реальний випадок - "БЗ" поза діапазоном
    # рапортів), переноситься на всі наступні порожні колонки, доки не
    # трапиться наступний вписаний статус чи не скінчаться колонки. Порожні
    # колонки до першого такого статусу лишаються порожніми - починати нема
    # з чого.
    tail_dates = [d for d in ordered_dates if d > last_report_date]

    for normalized, row_idx in person_rows.items():
        manual_columns = {col_idx for col_idx, _day in timesheet.date_columns
                          if split_not_paid(timesheet.ws.cell(row=row_idx, column=col_idx).value)[0]}
        baseline_cell = timesheet.ws.cell(row=row_idx, column=timesheet.date_columns[0][0])
        baseline_status, not_paid = split_not_paid(baseline_cell.value)
        if not_paid:
            baseline_cell.value = baseline_status
            timesheet.not_paid.add((row_idx, ordered_dates[0]))
        current_status = baseline_cell.value
        # Значення базової колонки не змінюється - лише заливка, щоб колір
        # відповідав решті рядка.
        _paint(baseline_cell, current_status)
        deferred_status = _status_after_baseline_day(
            events_by_person_date.get((normalized, ordered_dates[0])), current_status, ordered_dates[0])
        for date_value in fill_dates:
            event = events_by_person_date.get((normalized, date_value))
            existing_value, marked = split_not_paid(
                timesheet.ws.cell(row=row_idx, column=date_col_by_date[date_value]).value)
            if marked:
                not_paid = True
            elif existing_value or event is not None:
                not_paid = False
            if not_paid:
                timesheet.not_paid.add((row_idx, date_value))
            next_deferred_status = None
            if event is not None and event.get("after_hours") and event["status"] == DEFAULT_STATUS:
                current_status = existing_value or AFTER_HOURS_ARRIVAL_STATUS
                next_deferred_status = event["status"]
                if current_status == AFTER_HOURS_ARRIVAL_STATUS:
                    timesheet.after_hours_arrivals.add((row_idx, date_value))
            elif existing_value and event is not None and existing_value != event["status"]:
                # Статус, вписаний вручну в resources/ОБЛІК.xlsx, має перевагу
                # над подією з рапорту, навіть коли рапорт на ту саму дату каже
                # інше (людина фактично прибула в ППД, а рапорт пише лише
                # загальне "прибув в район виконання завдань"). Мовчки, без
                # запису на ручну перевірку: цим значенням людина керує сама.
                current_status = existing_value
                # Подія "після 17:00" (content/daily_report_reader.py) при цьому
                # не губиться: вписаний вручну статус описує сам день, а подія -
                # вечір, тож вона діє з наступного дня (якщо на нього немає
                # власної події чи вписаного статусу).
                if event.get("after_hours"):
                    next_deferred_status = event["status"]
            elif event is not None:
                current_status = _event_status(event, current_status)
            else:
                # Події на цю дату немає, але в resources/ОБЛІК.xlsx уже вписано
                # інший статус (не порожньо й не той, що переноситься) - він
                # стає новим якорем, як і подія з рапорту. Реальний випадок:
                # "БЗ", вписаний вручну на дату всередині діапазону рапортів.
                if existing_value and existing_value != current_status:
                    current_status = existing_value
                elif not existing_value and deferred_status is not None:
                    current_status = deferred_status
            deferred_status = next_deferred_status
            cell = timesheet.ws.cell(row=row_idx, column=date_col_by_date[date_value])
            cell.value = current_status  # і None: замість вписаного НеВип
            _paint(cell, current_status)

        tail_status, not_paid = None, False
        for date_value in tail_dates:
            cell = timesheet.ws.cell(row=row_idx, column=date_col_by_date[date_value])
            typed, marked = split_not_paid(cell.value)
            if marked:
                cell.value, not_paid = typed, True
            elif cell.value:
                not_paid = False
            if not_paid:
                timesheet.not_paid.add((row_idx, date_value))
            if cell.value:
                tail_status = cell.value
            elif tail_status is not None:
                cell.value = tail_status
            if tail_status is not None:
                _paint(cell, tail_status)

        _restore_leave_over_vlk(timesheet, row_idx, manual_columns)

    return unresolved


_NO_SUBDIVISION = "без підрозділу"  # людина на 30 з порожнім ПІДРОЗДІЛ


def _subdivision_key(value):
    """Підрозділ для порівняння: регістр і зайві пробіли не важать ("1 АЛЬФА" -
    "1 альфа")."""
    return " ".join(str(value or "").split()).casefold()


def _month_dates(timesheet):
    """Дні календарного місяця Табеля (найчастіший місяць серед колонок-дат:
    колонка останнього дня попереднього місяця - 31.10 у листопадовому Табелі
    - до нього не входить) -> {дата: колонка}. День, якого в Табелі немає,
    - колонка None."""
    (year, month), _count = Counter((day.year, day.month) for _col, day in timesheet.date_columns).most_common(1)[0]
    columns = {day: col_idx for col_idx, day in timesheet.date_columns}
    first = date(year, month, 1)
    following = date(year + month // 12, month % 12 + 1, 1)
    return {first + timedelta(days=offset): columns.get(first + timedelta(days=offset))
            for offset in range((following - first).days)}


def on_30_period(timesheet, until=None):
    """[(дата, колонка)] днів правила "на 30": з 1-го числа місяця Табеля до
    until включно (дата, яку користувач обрав на старті; рішення користувача
    08.12.2026 - місяць ще не минув, тож "увесь місяць" нікому не підходив),
    не пізніше кінця місяця; until None - увесь місяць. Дня, якого в Табелі
    немає, у переліку немає."""
    return [(day, col_idx) for day, col_idx in sorted(_month_dates(timesheet).items())
            if col_idx is not None and (until is None or day <= until)]


# Категорії виплати на службі, крім 30 (100, 70, 170), - людина вже не "на 30".
_DUTY_CATEGORIES_BUT_30 = tuple(category for category in PAYMENT_DUTY_CATEGORIES if category != MINIMUM_ON_30_CATEGORY)


def people_on_30(timesheet, excluded=MINIMUM_ON_30_EXCLUDED_NAMES, until=None):
    """{normalize_name(ПІБ): номер рядка} людей ОБЛІК для виплат на 30 за
    період on_30_period: хоч один день - категорія MINIMUM_ON_30_CATEGORY (30),
    і жодного дня з іншою категорією виплати на службі (100, 70, 170). Інші дні
    (ВП, ШП, 10, порожньо ...) не заважають - рішення користувача 08.12.2026:
    людина з ВП 01.12 і 30 з 02.12 по 08.12 (жодного 100) - на 30. Хто на
    останній заповнений день періоду в СЗЧ - не рахується. Категорія
    текстом ("30") - не категорія. Люди з excluded (таблиця "Не входять у
    мінімум на 30") не рахуються."""
    excluded_names = {normalize_name(name) for name in excluded}
    columns = [col_idx for _day, col_idx in on_30_period(timesheet, until)]
    people = {}
    for normalized, row_idx in timesheet.person_rows().items():
        if normalized in excluded_names:
            continue
        values = [timesheet.ws.cell(row=row_idx, column=col_idx).value for col_idx in columns]
        latest = next((value for value in reversed(values) if value not in (None, "")), None)
        if latest == MINIMUM_ON_30_ABSENT_STATUS:
            continue
        numbers = [value for value in values if _is_number(value)]
        if MINIMUM_ON_30_CATEGORY in numbers and not any(value in _DUTY_CATEGORIES_BUT_30 for value in numbers):
            people[normalized] = row_idx
    return people


def minimum_on_30_counts(timesheet, minimums=SUBDIVISION_MINIMUM_ON_30, excluded=MINIMUM_ON_30_EXCLUDED_NAMES,
                         until=None):
    """Люди на 30 (people_on_30) по підрозділах за колонкою ПІДРОЗДІЛ Табеля без
    урахування регістру: [{"subdivision", "count", "minimum"}] - спершу всі з
    minimums ({підрозділ: скільки людей}, колонка "Мінімум на 30" таблиці
    "Підрозділи") у їх порядку, хоч би й без жодної людини, далі решта, де хтось
    на 30: minimum None, назва з Табеля (порожня - _NO_SUBDIVISION)."""
    pidrozdil_col = timesheet.label_columns.get("ПІДРОЗДІЛ")
    counts, names = Counter(), {}
    for row_idx in people_on_30(timesheet, excluded, until).values():
        value = timesheet.ws.cell(row=row_idx, column=pidrozdil_col).value if pidrozdil_col else None
        key = _subdivision_key(value)
        counts[key] += 1
        names.setdefault(key, " ".join(str(value or "").split()) or _NO_SUBDIVISION)
    listed = {_subdivision_key(subdivision) for subdivision in minimums}
    return [
        {"subdivision": subdivision, "count": counts[_subdivision_key(subdivision)], "minimum": minimum}
        for subdivision, minimum in minimums.items()
    ] + [
        {"subdivision": names[key], "count": count, "minimum": None}
        for key, count in counts.items() if key not in listed
    ]


def minimum_on_30_shortfalls(timesheet, minimums=SUBDIVISION_MINIMUM_ON_30, excluded=MINIMUM_ON_30_EXCLUDED_NAMES,
                             until=None):
    """Рядки minimum_on_30_counts, де людей на 30 менше за мінімум підрозділу."""
    return [row for row in minimum_on_30_counts(timesheet, minimums, excluded, until)
            if row["minimum"] is not None and row["count"] < row["minimum"]]


def highlight_people_on_30(timesheet, excluded=MINIMUM_ON_30_EXCLUDED_NAMES, until=None):
    """Заливає клітинку ПІБ людей на 30 (people_on_30) кольором статусу 30 з
    таблиці "Статуси" (рішення користувача). Кольору для 30 немає - нічого не
    змінюється. Повертає кількість таких людей."""
    people = people_on_30(timesheet, excluded, until)
    fill = _fill_for_status(MINIMUM_ON_30_CATEGORY)
    if fill:
        pib_col = timesheet.label_columns[PIB_COLUMN_NAME]
        for row_idx in people.values():
            timesheet.ws.cell(row=row_idx, column=pib_col).fill = fill
    return len(people)


def fill_task_column(timesheet, tasks):
    """Колонка TASK_COLUMN_NAME одразу після ПІБ (рішення користувача): що
    кожна людина фактично виконує - tasks ({normalize_name(ПІБ): {"actual":
    ...}}, information_unit_reader.read_bchs_tasks: колонка "Завдання яке
    виконує військовослужбовець" під "ФАКТИЧНО" аркуша БЧС). Людини немає у
    файлах БЧС - клітинка порожня. Колонка вже є (напр. у resources/ОБЛІК.xlsx -
    минулий ОБЛІК для виплат) - оновлюється там, де стоїть. Завдань немає
    зовсім (немає файлів БЧС з цією колонкою) - табель не змінюється. Колонки-
    дати після вставки зсуваються, тож викликати - останнім перед save.
    Повертає, скільки людей мають завдання."""
    if not any(task.get("actual") for task in tasks.values()):
        return 0
    ws = timesheet.ws
    pib_col = timesheet.label_columns[PIB_COLUMN_NAME]
    col_idx = column_by_header(ws, TASK_COLUMN_NAME)
    if col_idx is None:
        col_idx = pib_col + 1
        timesheet.insert_column(col_idx)
        header = ws.cell(row=1, column=col_idx, value=TASK_COLUMN_NAME)
        header._style = copy(ws.cell(row=1, column=pib_col)._style)
    count = 0
    for row_idx in range(2, ws.max_row + 1):
        pib_raw = ws.cell(row=row_idx, column=pib_col).value
        if not pib_raw:
            continue
        task = (tasks.get(normalize_name(pib_raw)) or {}).get("actual")
        ws.cell(row=row_idx, column=col_idx).value = task
        count += bool(task)
    return count


def _is_number(value):
    return isinstance(value, (int, float)) and not isinstance(value, bool)


def _normalize_status_text(value):
    """Верхній регістр і згорнуті пробіли - для пошуку статусу в
    PAYMENT_STATUS_CONVERSIONS/PAYMENT_STATUS_OVERRIDES без урахування регістру
    чи зайвих пробілів. Значення з information_unit вводять вручну (напр.
    "БПШП " із зайвим пробілом), і точний пошук мовчки не знаходив ключ - без
    жодного повідомлення. У клітинку однаково пишеться значення з
    оригінального словника: функція лише для пошуку ключа."""
    return " ".join(value.split()).upper() if isinstance(value, str) else value


def _normalized_lookup(mapping):
    """{нормалізований_ключ: (оригінальний_ключ, значення), ...}."""
    return {_normalize_status_text(key): (key, value) for key, value in mapping.items()}


_NORMALIZED_PAYMENT_STATUS_CONVERSIONS = _normalized_lookup(PAYMENT_STATUS_CONVERSIONS)
_NORMALIZED_PAYMENT_STATUS_OVERRIDES = {
    _normalize_status_text(base_status): _normalized_lookup(override_map)
    for base_status, override_map in PAYMENT_STATUS_OVERRIDES.items()
}
_NORMALIZED_PAYMENT_STATUS_FALLBACKS = _normalized_lookup(PAYMENT_STATUS_FALLBACKS)
_NORMALIZED_PAYMENT_STATUS_PRIORITY = {
    frozenset(_normalize_status_text(status) for status in pair): winner
    for pair, winner in PAYMENT_STATUS_PRIORITY.items()
}

# Скільки різних ключів PAYMENT_STATUS_CONVERSIONS дають те саме значення (напр.
# "ЗВФН"/"ЛМР" - обидва в "10_МЕД"). Такі клітинки фарбуються за новим
# значенням (STATUS_COLORS["10_МЕД"]), а не за колишнім статусом, у якого
# свій колір, - інакше той самий "10_МЕД" мав би різні кольори. Конвертації
# з єдиним джерелом (напр. "ППД" -> 10) фарбуються за колишнім статусом (як
# підтвердив користувач): там неоднозначності немає.
_CONVERSION_VALUE_COUNTS = Counter(PAYMENT_STATUS_CONVERSIONS.values())


def _resolve_value_priority_conflict(values):
    """Якщо серед values (після нормалізації) рівно два різні значення і ця
    пара - ключ у PAYMENT_STATUS_PRIORITY (словник веде сам користувач),
    повертає [переможець] замість values. Так суперечність між файлами
    information_unit для однієї людини й дати розв'язується автоматично, і
    переможець далі йде звичайним шляхом (PAYMENT_STATUS_OVERRIDES[DEFAULT_STATUS]),
    а не на ручну перевірку як "не єдине значення". Реальний випадок: "БЗ"
    (зниклий безвісти) має переважати "Розп" (розпорядження).

    values повертаються без змін, якщо різних значень не два (0-1 -
    суперечності немає, 3 і більше - неоднозначно) чи для пари немає запису в
    PAYMENT_STATUS_PRIORITY."""
    normalized_values = {_normalize_status_text(value) for value in values}
    if len(normalized_values) != 2:
        return values
    winner = _NORMALIZED_PAYMENT_STATUS_PRIORITY.get(frozenset(normalized_values))
    return [winner] if winner is not None else values


def _unit_value_over_status(normalized_status, values):
    """Значення файлів information_unit, яке за PAYMENT_STATUS_PRIORITY
    (таблиця "Пріоритет статусів", її веде користувач) переважає статус самої
    клітинки ОБЛІК, або None. Лише коли файли на цю дату одностайні (одне
    значення), воно інше, ніж статус клітинки, і пара (статус, значення) є в
    таблиці з переможцем-значенням. Реальний випадок: в ОБЛІК "ЛМР" (з
    рапорту), командир роти подає "БПШП" - за рядком "ЛМР / БПШП / БПШП"
    правильним є БПШП. Пари, якої в таблиці немає, ніщо не змінює."""
    if normalized_status is None or not values:
        return None
    normalized_values = {_normalize_status_text(value) for value in values}
    if len(normalized_values) != 1:
        return None
    normalized_value = next(iter(normalized_values))
    if normalized_value == normalized_status:
        return None
    winner = _NORMALIZED_PAYMENT_STATUS_PRIORITY.get(frozenset({normalized_status, normalized_value}))
    if winner is None or _normalize_status_text(winner) != normalized_value:
        return None
    return winner


def _explicit_override(normalized_status, values):
    """(значення підрозділу, що записати) з рядка PAYMENT_STATUS_OVERRIDES
    (таблиця "Заміни для виплат") для статусу клітинки й одностайного значення
    файлів information_unit на цю дату, або None. Суперечність файлів
    спершу розв'язує PAYMENT_STATUS_PRIORITY (_resolve_value_priority_conflict),
    як і в кроці 2 apply_payment_values."""
    override_map = _NORMALIZED_PAYMENT_STATUS_OVERRIDES.get(normalized_status)
    if not override_map:
        return None
    normalized_values = {_normalize_status_text(value) for value in _resolve_value_priority_conflict(values or [])}
    if len(normalized_values) != 1:
        return None
    return override_map.get(next(iter(normalized_values)))


def _remember_status_behind_value(timesheet, row_idx, date_value, status, new_value):
    """Статус-текст, який замінили: Timesheet.statuses_behind_numbers, коли він
    став числом, і statuses_behind_categories, коли іншим текстом."""
    if not isinstance(status, str):
        return
    if _is_number(new_value):
        timesheet.statuses_behind_numbers[(row_idx, date_value)] = status
    elif new_value != status:
        timesheet.statuses_behind_categories[(row_idx, date_value)] = status


def _days_before_first_status(timesheet, row_idx):
    """Дати до першої непорожньої клітинки рядка (людина ще не прибула);
    рядок без жодного статусу - порожня множина."""
    before = set()
    for col_idx, date_value in sorted(timesheet.date_columns, key=lambda item: item[1]):
        if timesheet.ws.cell(row=row_idx, column=col_idx).value is not None:
            return before
        before.add(date_value)
    return set()


def apply_payment_values(timesheet, payment_values):
    """Другий прохід табеля для виплат: замінює статуси на категорії виплати.

    0. Якщо файли information_unit на цю дату одностайно подають інше
       значення, ніж статус клітинки, і в PAYMENT_STATUS_PRIORITY (таблиця
       "Пріоритет статусів") для цієї пари переможець - значення підрозділу,
       клітинка далі йде так, ніби в ОБЛІК був цей переможець
       (_unit_value_over_status; напр. "ЛМР" в ОБЛІК, "БПШП" у файлі роти -
       100_БПШП). Пари, якої в таблиці немає, крок не чіпає.

    1. Клітинка зі статусом з PAYMENT_STATUS_CONVERSIONS (напр. "ППД",
       "БПШП") одразу й без умов отримує фіксоване значення зі словника - той
       самий статус завжди дає той самий запис, хоч би що казав
       information_unit. Винятки: пара з кроку 0 і явний рядок
       PAYMENT_STATUS_OVERRIDES ("Заміни для виплат") для цього статусу й
       одностайного значення підрозділу (_explicit_override; напр. "ЛМР |
       БПШП | 100_БПШП") - тоді пишеться значення з цього рядка.

    2. Клітинка зі статусом з PAYMENT_STATUS_OVERRIDES (напр. "ВД",
       DEFAULT_STATUS): якщо payment_values для цих людини й дати дає рівно
       одне значення і воно є ключем мапи замінників цього статусу, статус
       замінюється на відповідне значення з мапи - не обов'язково той самий
       текст. Реальні випадки: "ВД" в ОБЛІК, файл каже "Навч" - стає "Навч";
       "РВЗ", файл каже "БЗВП" чи "Адап" - по суті та сама причина, що й
       "ППД" (категорія 10), тож стає числом 10; "РВЗ", файл каже "ЗВФН" чи
       "ЛМР" - стає "10_МЕД". Заливка - за новим значенням (кожна
       категорія 10/30/70/100/170 має свій колір). Для "ВД"-подібних статусів
       суперечність чи невідоме значення лишають статус як є, без запису:
       "ВД" сам собою уваги не потребує, а статус з PAYMENT_STATUS_FALLBACKS
       (новоприбулий) стає його значенням. Для DEFAULT_STATUS обробка йде далі.

    3. Клітинка з DEFAULT_STATUS ("РВЗ") або порожня (новоприбулу людину щойно
       додали до Табеля, і статусу ще немає ні базового, ні з рапорту - це те
       саме "ще не визначено"), якщо замінник вище не спрацював, отримує
       категорію виплати з payment_values ({(normalize_name(ПІБ), date):
       [значення, ...]}, read_payment_values). Спершу
       _resolve_value_priority_conflict: два суперечливі значення з пари в
       PAYMENT_STATUS_PRIORITY розв'язуються на користь переможця. Значення
       підставляється, лише якщо лишилось рівно одне число. Інша суперечність
       чи нечислове значення для "РВЗ" мовчки не застосовується, а йде на
       ручну перевірку.

    Порожні клітинки ДО першого статусу людини не заповнюються зовсім:
    людина прибула пізніше (рапорт чи ОБЛІК.xlsx дає статус лише з дня
    прибуття), тож до того її в батальйоні немає, і ОБЛІК для виплат має
    починатися з того самого дня, що й стройовий (реальний випадок 18.12.2026:
    у файлі БЧС підрозділу ППД на день раніше за дату прибуття в рапорті -
    ОБЛІК для виплат починався на день раніше за стройовий). Людину без
    жодного статусу це не стосується - її заповнює information_unit.

    Для порожньої клітинки правило м'якше (рішення користувача): одне
    узгоджене значення information_unit, навіть нечислове й без запису серед
    замінників (напр. "ВП"/"СЗЧ" - і так зрозумілі статуси), записується
    напряму й мовчки: іншого джерела статусу в новоприбулої людини немає.
    Справжня суперечність (два різні значення на дату) лишає клітинку
    порожньою - теж мовчки. "Підрозділ ще не подав дані" (людини й дати
    немає в payment_values) пишеться на кожну дату лише для "РВЗ"; для
    порожньої клітинки це було б ~30 однакових записів на людину, тож
    замість них - один підсумковий запис наприкінці (див. нижче).

    Увесь пошук у PAYMENT_STATUS_CONVERSIONS/PAYMENT_STATUS_OVERRIDES - без
    урахування регістру й зайвих пробілів (_normalize_status_text): значення
    information_unit вводять вручну, і зайвий пробіл інакше мовчки ламав би
    заміну.

    Наприкінці: якщо в людини жодна колонка-дата так і не отримала значення
    (ні базового статусу в ОБЛІК.xlsx, ні події з рапорту, ні даних
    information_unit), - один запис на ручну перевірку: треба вписати
    базовий статус вручну. Якщо information_unit дав хоч одне значення, цього
    запису немає - саме так прибрано колишні хибні "усі колонки-дати порожні"
    для новоприбулих, чиї дані вже підставлено.

    Повертає [{"reason", ...}] - записи на ручну перевірку."""
    pib_col = timesheet.label_columns[PIB_COLUMN_NAME]
    pidrozdil_col = timesheet.label_columns.get("ПІДРОЗДІЛ")
    unresolved = []

    for normalized, row_idx in timesheet.person_rows().items():
        pib_raw = timesheet.ws.cell(row=row_idx, column=pib_col).value
        # Хто має подати дані - підрозділ людини з колонки ПІДРОЗДІЛ (рішення
        # користувача: у файлі ручної перевірки було не видно, кого питати).
        pidrozdil = " ".join(str(timesheet.ws.cell(row=row_idx, column=pidrozdil_col).value or "").split()) \
            if pidrozdil_col else ""
        missing_data_unit = f"підрозділ \"{pidrozdil}\"" if pidrozdil else "підрозділ"
        has_any_value = False
        # Дні до першого статусу - людина ще не прибула (див. вище).
        not_arrived = _days_before_first_status(timesheet, row_idx)
        for col_idx, date_value in timesheet.date_columns:
            if date_value in not_arrived:
                continue
            cell = timesheet.ws.cell(row=row_idx, column=col_idx)
            status = cell.value
            if status is not None:
                has_any_value = True
            normalized_status = _normalize_status_text(status)

            # 0. Пара (статус клітинки, одностайне значення підрозділу) з
            # "Пріоритет статусів", де переміг підрозділ: далі клітинка йде
            # так, ніби в ОБЛІК був статус-переможець (напр. "ЛМР" ->
            # "БПШП" -> "Записати завжди" 100_БПШП).
            unit_winner = _unit_value_over_status(normalized_status, payment_values.get((normalized, date_value)))
            if unit_winner is not None:
                status = unit_winner
                normalized_status = _normalize_status_text(unit_winner)
                cell.value = unit_winner
                _paint(cell, unit_winner)

            conversion_entry = _NORMALIZED_PAYMENT_STATUS_CONVERSIONS.get(normalized_status)
            # Явний рядок "Заміни для виплат" для цього статусу й того, що
            # одностайно подає підрозділ, важливіший за "Записати завжди"
            # (рішення користувача, реальний випадок: рядок "ЛМР | БПШП |
            # 100_БПШП" не діяв - ЛМР завжди ставав 10_МЕД).
            override_entry = _explicit_override(normalized_status, payment_values.get((normalized, date_value)))
            if conversion_entry is not None and override_entry is not None:
                original_value, new_value = override_entry
                cell.value = new_value
                _paint(cell, new_value)
                _remember_status_behind_value(timesheet, row_idx, date_value, original_value, new_value)
                has_any_value = True
                continue
            if conversion_entry is not None:
                original_status, new_value = conversion_entry
                # Кілька різних статусів, що ведуть до того самого значення
                # (напр. "ЗВФН"/"ЛМР" - обидва в "10_МЕД"), фарбуються за
                # новим значенням, щоб однакова клітинка завжди мала той самий
                # колір. Статуси з єдиним джерелом (напр. "ППД" -> 10) - за
                # колишнім статусом (_CONVERSION_VALUE_COUNTS).
                color_key = new_value if _CONVERSION_VALUE_COUNTS[new_value] > 1 else original_status
                cell.value = new_value
                _paint(cell, color_key)
                _remember_status_behind_value(timesheet, row_idx, date_value, original_status, new_value)
                has_any_value = True
                continue

            values = _resolve_value_priority_conflict(payment_values.get((normalized, date_value)) or [])
            unique_values = set(values)

            # Порожня клітинка й одне узгоджене значення information_unit, яке
            # саме є ключем PAYMENT_STATUS_CONVERSIONS (напр. "ППД"/"БПШП"/
            # "ВПБП"/"БЗ"/"полон"/"Інт"), конвертується так само, як коли це
            # статус самої клітинки: "ВПБП" має стати "100_ВПБП" (як підтвердив
            # користувач), ніби Табель сам написав "ВПБП". Лише для порожньої
            # клітинки: "РВЗ" ніколи не буває ключем PAYMENT_STATUS_CONVERSIONS.
            if normalized_status is None and len(unique_values) == 1:
                conversion_entry = _NORMALIZED_PAYMENT_STATUS_CONVERSIONS.get(_normalize_status_text(values[0]))
                if conversion_entry is not None:
                    original_status, new_value = conversion_entry
                    color_key = new_value if _CONVERSION_VALUE_COUNTS[new_value] > 1 else original_status
                    cell.value = new_value
                    _paint(cell, color_key)
                    _remember_status_behind_value(timesheet, row_idx, date_value, original_status, new_value)
                    has_any_value = True
                    continue

            # Порожня клітинка шукає мапу замінників за DEFAULT_STATUS ("РВЗ"):
            # власного запису для None немає, а порожньо тут означає те саме "ще
            # не визначено". Без цього текстові замінники ("НОВ" -> "НОВ" тощо)
            # не спрацьовували б для новоприбулих, і кожна така дата хибно
            # падала б у "не єдине числове значення".
            override_map = _NORMALIZED_PAYMENT_STATUS_OVERRIDES.get(normalized_status or DEFAULT_STATUS)
            if override_map:
                # Порівнюються нормалізовані форми: два файли з "БПШП" і "бпшп" -
                # це та сама відповідь, а не суперечність.
                normalized_values = {_normalize_status_text(value) for value in values}
                if len(normalized_values) == 1:
                    override_entry = override_map.get(next(iter(normalized_values)))
                    if override_entry is not None:
                        original_value, new_status = override_entry
                        cell.value = new_status
                        _paint(cell, new_status)
                        _remember_status_behind_value(timesheet, row_idx, date_value, original_value, new_status)
                        has_any_value = True
                        continue

            # Порожня клітинка йде тим самим шляхом підстановки категорії, що й
            # DEFAULT_STATUS ("РВЗ"): новоприбулу людину додано до Табеля без
            # жодного статусу (у рапортах її немає, лише в information_unit),
            # тож information_unit може заповнити її так само.
            if normalized_status not in (DEFAULT_STATUS, None):
                fallback_entry = _NORMALIZED_PAYMENT_STATUS_FALLBACKS.get(normalized_status)
                if fallback_entry is not None:
                    original_status, new_value = fallback_entry
                    cell.value = new_value
                    _paint(cell, new_value)
                    _remember_status_behind_value(timesheet, row_idx, date_value, original_status, new_value)
                continue

            date_text = date_value.strftime("%d.%m.%Y")
            if not values:
                # "Підрозділ ще не подав дані" має сенс лише для "РВЗ": людина
                # вже на обліку, просто категорії на цю дату ще немає. Для
                # порожньої клітинки (новоприбулий без жодних даних) запис на
                # кожну з ~30 дат не пишеться - замість нього один підсумковий
                # запис наприкінці, якщо жодна дата так нічого й не отримала.
                if normalized_status == DEFAULT_STATUS:
                    unresolved.append({
                        "reason": f"Немає категорії виплати для \"{pib_raw}\" на {date_text} - {missing_data_unit} ще не подав дані.",
                        "pib_raw": pib_raw, "report_date": date_value,
                    })
                continue

            if len(unique_values) > 1 or not _is_number(values[0]):
                if normalized_status is None:
                    # Порожня клітинка й одне узгоджене значення information_unit,
                    # яке не число і не підійшло під жодну мапу вище (напр.
                    # "ВП"/"СЗЧ" - і так зрозумілі статуси, просто без
                    # конвертації). Для новоприбулого без іншого джерела воно
                    # записується напряму й мовчки (рішення користувача).
                    # Справжня суперечність (два різні значення) лишає клітинку
                    # порожньою - теж мовчки, як і "немає даних" вище.
                    if len(unique_values) == 1:
                        cell.value = values[0]
                        has_any_value = True
                        _paint(cell, values[0])
                    continue

                unresolved.append({
                    "reason": (
                        f"\"{pib_raw}\" {date_text}: підрозділ подає {sorted(map(str, unique_values))} - "
                        f"не єдине числове значення категорії виплати, статус \"{normalized_status}\" лишено як є."
                    ),
                    "pib_raw": pib_raw, "report_date": date_value,
                })
                continue

            cell.value = values[0]
            has_any_value = True
            _paint(cell, values[0])

        # Людину щойно додали до Табеля без базового статусу, жоден рапорт її
        # не згадує, і information_unit теж не дав жодного значення: будувати
        # нема на чому, тож один явний запис на ручну перевірку. Якщо
        # information_unit дав хоч щось, запису немає - користувач просив, щоб
        # таких помилок у txt не було, коли значення підставилось.
        if not has_any_value:
            unresolved.append({
                "reason": (
                    f"\"{pib_raw}\": усі колонки-дати порожні - немає базового статусу в {timesheet.file_path} "
                    "і жодних даних від information_unit. Впишіть базовий статус уручну."
                ),
                "pib_raw": pib_raw, "report_date": None,
            })

    return unresolved
