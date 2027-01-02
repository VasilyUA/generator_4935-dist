"""Відомість РОП-ВОП підрозділу (resources/schedule_unit/ДД.ММ.РРРР) -
позначки по днях, хоч би в якому вигляді її надіслали:

- Excel (.xlsx/.xlsm/.xls) - schedule_reader.read_schedule_marks, як і
  відомість батальйону;
- PDF з текстом чи Word з таблицею - таблиця з колонкою "Прізвище..."/"ПІБ"
  і колонками днів 1..31 (заголовок днів може бути рядком нижче), до першого
  порожнього ПІБ; таблиця без заголовка на новій сторінці - продовження;
- скан, фото, Word із фото - content/schedule_grid_ocr.py.

Місяць - з назви місяця в заголовку ("за грудень 2026"), якщо є: точна
форма назви (не "Березняк" з колонки ПІБ), і перед нею "за"/"на" чи після
неї рік."""

import os
import re
from collections import Counter
from dataclasses import dataclass, field

from content.ocr_engine import IMAGE_EXTENSIONS, OcrUnavailable, fold
from content.oblik_timesheet import normalize_name
from content.pdf_text import pdf_blocks, scan_pages
from content.schedule_grid_ocr import read_schedule_scan
from content.schedule_reader import _ATTACHMENT_SUFFIX_RE, _header_row_and_columns, read_schedule_marks
from content.unit_documents import SCAN_METHOD, TEXT_METHOD, _docx_blocks, is_lock_file, unit_of_file

EXCEL_EXTENSIONS = (".xlsx", ".xlsm", ".xls")
UNIT_FROM_FILE_NAME = "назва файлу"
UNIT_FROM_PEOPLE = "за людьми з відомості"

_DAY_CELL_RE = re.compile(r"^\d{1,2}$")
_MIN_DAY_COLUMNS = 5
_HEADER_DEPTH = 3
# Назви місяців після fold (і -> и): називний, родовий і місцевий відмінки.
_MONTH_FORMS = {
    form: number for number, forms in enumerate((
        ("сичень", "сичня", "сични"), ("лютий", "лютого", "лютому"), ("березень", "березня", "березни"),
        ("квитень", "квитня", "квитни"), ("травень", "травня", "травни"), ("червень", "червня", "червни"),
        ("липень", "липня", "липни"), ("серпень", "серпня", "серпни"), ("вересень", "вересня", "вересни"),
        ("жовтень", "жовтня", "жовтни"), ("листопад", "листопада", "листопади"), ("грудень", "грудня", "грудни"),
    ), start=1) for form in forms
}
_MONTH_RE = re.compile(r"(?:\b(за|на)\s+)?\b(" + "|".join(sorted(_MONTH_FORMS, key=len, reverse=True)) + r")\b"
                       r"(?:\s+(20\d\d))?")


@dataclass
class UnitSchedule:
    """Відомість одного файлу:
    - marks - {(normalize_name(ПІБ), день): позначка в нижньому регістрі};
    - people - {key: {"pib", "rank"}} - усі люди відомості, зокрема без позначок;
    - unreadable - {(key, день)} - клітинки скану без певної позначки;
    - manual_rows - рядки скану, де людину не впізнано: (текст, дні з позначками);
    - month - (рік чи None, місяць) з заголовка, None - не знайдено."""
    path: str
    unit: str = None
    unit_source: str = ""
    method: str = ""
    marks: dict = field(default_factory=dict)
    people: dict = field(default_factory=dict)
    unreadable: set = field(default_factory=set)
    manual_rows: list = field(default_factory=list)
    month: tuple = None
    text: str = ""
    reason: str = ""

    @property
    def file_name(self):
        return os.path.basename(self.path)

    @property
    def is_read(self):
        return bool(self.method) and bool(self.people)

    @property
    def last_day(self):
        """Останній день з будь-якою позначкою (чи нечитаною клітинкою) або 0."""
        return max((day for _key, day in list(self.marks) + list(self.unreadable)), default=0)


def month_of_text(text):
    """(рік чи None, місяць) першої назви місяця в тексті, перед якою "за" чи
    "на" або після якої рік ("за грудень", "грудня 2026"), чи None."""
    for match in _MONTH_RE.finditer(fold(text)):
        if match.group(1) or match.group(3):
            return (int(match.group(3)) if match.group(3) else None), _MONTH_FORMS[match.group(2)]
    return None


# ---------------------------------------------------------------- Excel


def _excel_title(path):
    """Текст рядків над заголовком таблиці активного аркуша (там назва
    місяця; нижче - ПІБ, серед яких бувають і "Грудень", і "Березняк")."""
    import content.information_unit_reader as iur
    try:
        ws = iur._load_workbook(path).active
    except Exception:  # пошкоджений файл - про це скаже read_schedule_marks
        return ""
    header = _header_row_and_columns(ws)
    last_row = header[0] - 1 if header else 20
    texts = []
    for row in range(1, min(ws.max_row, last_row) + 1):
        for col in range(1, min(ws.max_column, 60) + 1):
            value = ws.cell(row=row, column=col).value
            if isinstance(value, str) and value.strip():
                texts.append(value.strip())
    return " ".join(texts)


def _read_excel(path, schedule):
    marks, people = read_schedule_marks(path)
    schedule.marks = marks
    schedule.people = {key: {"pib": person["pib_raw"], "rank": person.get("zvannya") or ""}
                       for key, person in people.items()}
    schedule.text = _excel_title(path)
    if people:
        schedule.method = TEXT_METHOD
    else:
        schedule.reason = "не знайдено заголовка з колонкою ПІБ і днями 01..31"


# ---------------------------------------------------------------- таблиці PDF / Word


def _table_header(rows):
    """(перший рядок даних, колонка ПІБ, {день: колонка}, колонка звання) чи None."""
    for index, row in enumerate(rows[:6]):
        lowered = [str(cell or "").lower() for cell in row]
        pib = next((i for i, text in enumerate(lowered) if "прізвищ" in text or re.search(r"\bпіб\b", text)), None)
        if pib is None:
            continue
        rank = next((i for i, text in enumerate(lowered) if "звання" in text), None)
        for depth in range(_HEADER_DEPTH):
            if index + depth >= len(rows):
                break
            days = {int(cell): col for col, cell in enumerate(rows[index + depth])
                    if _DAY_CELL_RE.match(str(cell or "").strip()) and 1 <= int(cell) <= 31 and col != pib}
            if len(days) >= _MIN_DAY_COLUMNS:
                return index + depth + 1, pib, days, rank
        return None
    return None


def _clean_pib(value):
    text = " ".join(str(value or "").split())
    return _ATTACHMENT_SUFFIX_RE.sub("", text).strip()


def _read_tables(blocks, schedule):
    columns, width = None, None
    for kind, rows in blocks:
        if kind != "table" or not rows:
            continue
        header = _table_header(rows)
        if header is not None:
            start, pib_col, days, rank_col = header
            columns = (pib_col, days, rank_col)
            width = len(rows[start - 1])
        elif columns is not None and len(rows[0]) == width:
            start = 0  # продовження таблиці на новій сторінці
            pib_col, days, rank_col = columns
        else:
            continue
        for row in rows[start:]:
            pib = _clean_pib(row[pib_col] if pib_col < len(row) else "")
            if not pib:
                break  # під таблицею - підпис
            key = normalize_name(pib)
            rank = row[rank_col] if rank_col is not None and rank_col < len(row) else ""
            schedule.people.setdefault(key, {"pib": pib, "rank": rank or ""})
            for day, col in days.items():
                value = str(row[col] if col < len(row) else "").strip().lower()
                if value:
                    schedule.marks[(key, day)] = value
    if schedule.people:
        schedule.method = TEXT_METHOD


def _blocks_text(blocks):
    """Текст для пошуку місяця: рядки тексту й заголовок таблиці (до рядка з
    "прізвищ"/"ПІБ" включно - нижче вже люди)."""
    parts = []
    for kind, value in blocks:
        if kind == "text":
            parts.append(value)
        elif kind == "table":
            header = _table_header(value)
            parts.extend(cell for row in value[:header[0] if header else 1] for cell in row if cell)
    return "\n".join(parts)


def _read_scan(path, schedule, people, cache_dir, page_numbers=None):
    scan = read_schedule_scan(path, people, cache_dir=cache_dir, page_numbers=page_numbers)
    schedule.text = "\n".join(part for part in (schedule.text, scan.text) if part)
    if scan.reason and not scan.people:
        schedule.reason = scan.reason
        return
    schedule.method = schedule.method or SCAN_METHOD
    for key, person in scan.people.items():
        schedule.people.setdefault(key, {"pib": person.pib, "rank": person.rank or ""})
    schedule.marks.update(scan.marks)
    schedule.unreadable |= scan.unreadable
    schedule.manual_rows.extend(scan.manual_rows)
    if not scan.people:
        schedule.reason = "на скані не впізнано жодної людини"


# ---------------------------------------------------------------- відомість


def _unit_by_people(schedule, units_by_key):
    units = Counter(units_by_key[key] for key in schedule.people if units_by_key.get(key))
    if not units:
        return None
    unit, count = units.most_common(1)[0]
    return unit if count * 2 > sum(units.values()) else None


def read_unit_schedule(path, people, cache_dir=None, units_by_key=None):
    """UnitSchedule файлу path. people - кандидати для сканів
    (unit_documents.Person), units_by_key - {key: підрозділ} для файлів без
    підрозділу в назві."""
    schedule = UnitSchedule(path)
    extension = os.path.splitext(path)[1].lower()
    try:
        if extension in EXCEL_EXTENSIONS:
            _read_excel(path, schedule)
        elif extension == ".pdf":
            blocks = pdf_blocks(path)
            schedule.text = _blocks_text(blocks)
            _read_tables(blocks, schedule)
            scans = scan_pages(blocks)
            if scans:
                _read_scan(path, schedule, people, cache_dir, page_numbers=scans)
            elif not schedule.people:
                schedule.reason = "у PDF не знайдено таблиці відомості (ПІБ і дні 01..31)"
        elif extension == ".docx":
            blocks = _docx_blocks(path)
            schedule.text = _blocks_text(blocks)
            _read_tables(blocks, schedule)
            if not schedule.people:
                _read_scan(path, schedule, people, cache_dir)
        elif extension in IMAGE_EXTENSIONS:
            _read_scan(path, schedule, people, cache_dir)
        elif extension == ".doc":
            schedule.reason = "формат .doc не підтримується - потрібен .docx, .xlsx чи PDF"
        else:
            schedule.reason = f"формат {extension or 'без розширення'} не підтримується"
    except OcrUnavailable as e:
        schedule.reason = f"розпізнавання недоступне: {e}"
    except Exception as e:  # пошкоджений файл - звірка решти йде далі
        schedule.reason = f"не вдалося прочитати файл: {e}"
    if schedule.is_read:
        schedule.reason = ""
    schedule.month = month_of_text(schedule.text)

    schedule.unit = unit_of_file(path)
    if schedule.unit:
        schedule.unit_source = UNIT_FROM_FILE_NAME
    else:
        schedule.unit = _unit_by_people(schedule, units_by_key or {})
        schedule.unit_source = UNIT_FROM_PEOPLE if schedule.unit else ""
    return schedule


def schedule_files(directory):
    """Файли відомостей теки дати (без тимчасових файлів і теки кешу)."""
    if not os.path.isdir(directory):
        return []
    return sorted(
        os.path.join(directory, name) for name in os.listdir(directory)
        if os.path.isfile(os.path.join(directory, name)) and not name.startswith(".")
        and not is_lock_file(name)
    )
