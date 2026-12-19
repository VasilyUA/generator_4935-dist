"""Спільне для рапортів і відомостей РОП-ВОП підрозділів: вид документа, його
текст (Word, PDF з текстом чи скан/фото через OCR), люди-кандидати й пошук
людини серед розпізнаних слів.

Скан не має тексту, тож людей на ньому шукаємо серед відомих: ОБЛІК.xlsx,
файли БЧС за дату і рапорт батальйону (там і щойно прибулі, яких ще немає в
ОБЛІК). Збіг - прізвище схоже щонайменше на _SURNAME_RATIO і поруч, у тому
самому рядку, ім'я чи по батькові - на _OTHER_RATIO (перевірено на реальних
сканах: ПІБ читаються зі збігом 1.00, а підпис командира без дати поруч не
рахується змінами - це вирішує читач рапорту). Прізвище, схоже менше ніж на
_SURE_SURNAME_RATIO, - лише разом з іменем і по батькові. Або повне ПІБ одним рядком:
ім'я й по батькові одразу за словом збігаються на _LINE_NAME_RATIO - тоді
прізвище, яке OCR прочитав непевно, досить схожого на _UNSURE_SURNAME_RATIO
(на сканах плутаються П/Н, В/Б, губляться літери)."""

import difflib
import os
import re
from dataclasses import dataclass, field

from docx import Document

from constants import PERSONEL_LIST_FILE_NAME, PERSONEL_LIST_SHEET_NAME
from content.bchs_subdivisions import file_subdivision
from content.daily_report_reader import _iter_block_items
from content.excel_compat import load_workbook
from content.ocr_engine import (
    IMAGE_EXTENSIONS,
    OcrUnavailable,
    cache_dir_for,
    fold,
    fold_word,
    ocr_unavailable_reason,
    recognize_document,
)
from content.oblik_timesheet import normalize_name
from content.pdf_text import page_has_text, pdf_blocks, scan_pages

REPORT_KIND = "report"
SCHEDULE_KIND = "schedule"
OTHER_KIND = "other"

TEXT_METHOD = "текст"
SCAN_METHOD = "скан"

_SURNAME_RATIO = 0.8
_OTHER_RATIO = 0.75
# Прізвище, схоже менше ніж на стільки, - збіг лише разом з іменем І по
# батькові. Реальний випадок (рапорт-скан, 17.12.2026): інше прізвище,
# розпізнане впевнено, схоже на прізвище людини з ОБЛІК рівно на 0.80, а
# слово з сусіднього рядка - на її ім'я на 0.82; ім'я й по батькові поруч
# із самим прізвищем були зовсім інші - і людину, якої в рапорті немає,
# показало як "немає в рапорті батальйону".
_SURE_SURNAME_RATIO = 0.9
# ПІБ одним рядком ("ПРІЗВИЩЕ Ім'я По-батькові"): ім'я й по батькові - майже
# точно, прізвище з оцінкою OCR нижче _UNSURE_WORD_SCORE - від 0.7 (реальний
# скан: прізвища 0.73 і 0.74 з першою літерою Н замість П при імені й по
# батькові 1.00 - інакше рядок діставався людині з прізвищем, схожим на ім'я).
_LINE_NAME_RATIO = 0.9
_UNSURE_SURNAME_RATIO = 0.7
_UNSURE_WORD_SCORE = 0.9
# Сусіди слова-прізвища: до стількох висот рядка по вертикалі й горизонталі;
# слова "того самого рядка" - до _SAME_LINE висоти по вертикалі.
_NEAR_LINES = 3.5
_NEAR_WIDTH = 12
_SAME_LINE = 0.5

_SCHEDULE_NAME_RE = re.compile(r"роп|воп|відоміст|видомист", re.IGNORECASE)
_REPORT_NAME_RE = re.compile(r"рапорт", re.IGNORECASE)
_DAY_NUMBER_RE = re.compile(r"(?<![\d.])(0[1-9]|[12]\d|3[01])(?![\d.])")
_FOLDED_WORD_RE = re.compile(r"[а-я]+")
# Ключові слова - нечітко: OCR читає "РАПОРТ" і як "РАПОПТ".
_REPORT_WORDS = ("рапорт", "прибули", "вибули")
_KEYWORD_RATIO = 0.8
_MARK_RE = re.compile(r"(?<![а-я])(роп|воп|тмп|тот)(?![а-я])")
_LOCK_PREFIX = "~$"
# "Змін не відбулося", "змін не відбувалось", "без змін", "руху особового
# складу ... не відбулося" - у тексті після fold (і->и). Реченням вважаємо до
# 150 знаків без крапки.
NO_CHANGES_RE = re.compile(
    r"(?:змин|руху)[^.]{0,150}?\bне\s+(?:видбу|бул|сталос)|без\s+(?:будь-?яких\s+)?змин|змин\w*\s+(?:немае|нема)\b"
)


def kind_by_name(file_name):
    """REPORT_KIND / SCHEDULE_KIND за назвою файлу, None - назва нічого не
    каже. "Відомість" і "роп/воп" сильніші за "рапорт"."""
    stem = os.path.splitext(os.path.basename(file_name or ""))[0]
    if _SCHEDULE_NAME_RE.search(stem):
        return SCHEDULE_KIND
    if _REPORT_NAME_RE.search(stem):
        return REPORT_KIND
    return None


def kind_by_text(text):
    """Вид документа за його текстом (Word, PDF чи OCR), нечітко через fold:
    відомість - "відомість" і сітка днів чи позначки РОП/ВОП; рапорт -
    "рапорт" чи розділи "прибули/вибули". Відпускний квиток (його фото
    надсилають у ту саму групу) має поля "прибув/вибув" і рапортом не є."""
    folded = fold(text)
    days = len(set(_DAY_NUMBER_RE.findall(folded)))
    marks = len(_MARK_RE.findall(folded))
    words = set(_FOLDED_WORD_RE.findall(folded))
    if "видомист" in folded and (days >= 15 or marks >= 3):
        return SCHEDULE_KIND
    if days >= 20 and marks >= 5:
        return SCHEDULE_KIND
    report_words = {keyword for keyword in _REPORT_WORDS for word in words
                    if abs(len(word) - len(keyword)) <= 1 and ratio(word, keyword) >= _KEYWORD_RATIO}
    if "квиток" in words and "рапорт" not in report_words:
        return OTHER_KIND
    if report_words or (NO_CHANGES_RE.search(folded) and "доповидаю" in words):
        return REPORT_KIND
    return OTHER_KIND


# ---------------------------------------------------------------- текст документа


@dataclass
class DocumentContent:
    """Прочитаний документ. method - TEXT_METHOD чи SCAN_METHOD ("" - не
    прочитано, причина в reason). blocks - [("text", рядок) | ("table",
    [[клітинка]])] з тексту; pages - [(номер, OcrPage)] розпізнаних сторінок."""
    method: str = ""
    blocks: list = field(default_factory=list)
    pages: list = field(default_factory=list)
    reason: str = ""

    @property
    def text(self):
        parts = []
        for kind, value in self.blocks:
            if kind == "text":
                parts.append(value)
            elif kind == "table":
                parts.extend(" ".join(cell for cell in row if cell) for row in value)
        parts.extend(page.text for _number, page in self.pages)
        return "\n".join(parts)


def _docx_blocks(path):
    from docx.table import Table
    blocks = []
    for block in _iter_block_items(Document(path)):
        if isinstance(block, Table):
            rows = [[" ".join(cell.text.split()) for cell in row.cells] for row in block.rows]
            blocks.append(("table", rows))
        else:
            text = " ".join(block.text.split())
            if text:
                blocks.append(("text", text))
    return blocks


def _ocr_pages(path, page_numbers=None, cache_dir=None):
    return recognize_document(path, cache_dir=cache_dir or cache_dir_for(path), page_numbers=page_numbers)


def read_document(path, cache_dir=None):
    """DocumentContent файлу: Word і PDF - текстом, сторінки-скани, фото й
    Word лише з фото - розпізнаванням (кеш - у cache_dir, за замовчуванням
    <тека файлу>/.ocr)."""
    extension = os.path.splitext(path)[1].lower()
    try:
        if extension == ".docx":
            blocks = _docx_blocks(path)
            content = DocumentContent(TEXT_METHOD, blocks)
            if page_has_text(content.text):
                return content
            pages = _ocr_pages(path, cache_dir=cache_dir)
            if pages:
                return DocumentContent(SCAN_METHOD, blocks, pages)
            if blocks:
                return content  # короткий текст без фото ("змін не відбулося")
            return DocumentContent("", blocks, reason="у файлі Word немає ні тексту, ні фото")
        if extension == ".pdf":
            blocks = pdf_blocks(path)
            scans = scan_pages(blocks)
            text_blocks = [block for block in blocks if block[0] != "scan"]
            if not scans:
                return DocumentContent(TEXT_METHOD, text_blocks)
            pages = _ocr_pages(path, page_numbers=scans, cache_dir=cache_dir)
            return DocumentContent(TEXT_METHOD if text_blocks else SCAN_METHOD, text_blocks, pages)
        if extension in IMAGE_EXTENSIONS:
            return DocumentContent(SCAN_METHOD, [], _ocr_pages(path, cache_dir=cache_dir))
    except OcrUnavailable as e:
        return DocumentContent("", reason=f"розпізнавання недоступне: {e}")
    except Exception as e:  # пошкоджений файл - звірка решти йде далі
        return DocumentContent("", reason=f"не вдалося прочитати файл: {e}")
    if extension == ".doc":
        return DocumentContent("", reason="формат .doc не підтримується - потрібен .docx чи PDF")
    return DocumentContent("", reason=f"формат {extension or 'без розширення'} не підтримується")


def classify_document(path, cache_dir=None):
    """(вид, DocumentContent): спершу за назвою, інакше за вмістом."""
    content = read_document(path, cache_dir=cache_dir)
    kind = kind_by_name(path) or (kind_by_text(content.text) if content.method else OTHER_KIND)
    return kind, content


def ocr_is_available():
    return ocr_unavailable_reason() is None


# ---------------------------------------------------------------- люди


@dataclass(frozen=True)
class Person:
    """Людина-кандидат: pib - як у джерелі, key - normalize_name, parts -
    fold_word кожного слова ПІБ, unit - підрозділ з BCHS_EXPECTED_SUBDIVISIONS
    (за ПІДРОЗДІЛ в ОБЛІК чи назвою файлу БЧС), source - звідки людина."""
    pib: str
    key: str
    parts: tuple
    unit: str = None
    rank: str = None
    source: str = ""


def make_person(pib, unit=None, rank=None, source=""):
    words = str(pib or "").split()
    parts = tuple(fold_word(word) for word in words)
    if len(parts) < 3 or not all(parts):
        return None
    return Person(" ".join(words), normalize_name(pib), parts, unit, rank, source)


def _header_index(header, *names):
    for index, value in enumerate(header):
        if str(value or "").strip().upper() in names:
            return index
    return None


def roster_people(path=PERSONEL_LIST_FILE_NAME, sheet_name=PERSONEL_LIST_SHEET_NAME):
    """Люди аркуша "Табель" ОБЛІК.xlsx з підрозділом (file_subdivision за
    колонкою ПІДРОЗДІЛ) і званням."""
    if not os.path.exists(path):
        return []
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        if sheet_name not in wb.sheetnames:
            return []
        rows = wb[sheet_name].iter_rows(values_only=True)
        header = next(rows, ())
        pib_col = _header_index(header, "ПІБ")
        unit_col = _header_index(header, "ПІДРОЗДІЛ")
        rank_col = _header_index(header, "ЗВАННЯ")
        if pib_col is None:
            return []
        people = []
        for row in rows:
            value = lambda col: row[col] if col is not None and col < len(row) else None  # noqa: E731
            unit = value(unit_col)
            person = make_person(value(pib_col), file_subdivision(str(unit)) if unit else None,
                                 value(rank_col), "ОБЛІК")
            if person:
                people.append(person)
        return people
    finally:
        wb.close()


def snapshot_people(snapshot, tabel_only=True):
    """Люди файлів БЧС (read_information_unit_snapshot) з підрозділом за назвою
    файлу. tabel_only - лише записи аркуша ТАБЕЛЬ."""
    people = {}
    for entries in snapshot.values():
        for entry in entries:
            if tabel_only and entry.sheet is None:
                continue
            person = make_person(entry.pib_raw, file_subdivision(entry.file_name), entry.zvannya, "БЧС")
            if person and person.key not in people:
                people[person.key] = person
    return list(people.values())


def merge_people(*groups):
    """Один Person на ПІБ: перший з груп (ОБЛІК першим - у ньому підрозділ і
    звання надійніші)."""
    merged = {}
    for group in groups:
        for person in group:
            merged.setdefault(person.key, person)
    return list(merged.values())


def ratio(left, right):
    return difflib.SequenceMatcher(None, left, right).ratio()


class PersonIndex:
    """Пошук людини серед розпізнаних слів (OcrBox)."""

    def __init__(self, people):
        self.people = list(people)
        self._by_letter = {}
        self._by_name_letter = {}
        for person in self.people:
            self._by_letter.setdefault(person.parts[0][:1], []).append(person)
            self._by_name_letter.setdefault(person.parts[1][:1], []).append(person)

    def _surname_candidates(self, word):
        if len(word) < 3:
            return ()
        return [person for person in self._by_letter.get(word[:1], ())
                if abs(len(person.parts[0]) - len(word)) <= 3]

    def best_match(self, surname_word, neighbours):
        """(Person, оцінка) чи None: surname_word - слово-прізвище (fold_word),
        neighbours - fold_word слів поруч (той самий рядок ПІБ). Оцінка - сума
        збігів прізвища й двох найкращих інших частин ПІБ серед сусідів (до 3)."""
        best = None
        for person in self._surname_candidates(surname_word):
            surname_score = ratio(surname_word, person.parts[0])
            if surname_score < _SURNAME_RATIO:
                continue
            others = sorted((max((ratio(word, part) for word in neighbours), default=0.0)
                             for part in person.parts[1:]), reverse=True)[:2]
            if not others or others[0] < _OTHER_RATIO:
                continue
            if surname_score < _SURE_SURNAME_RATIO and (len(others) < 2 or others[1] < _OTHER_RATIO):
                continue  # неточне прізвище - потрібні і ім'я, і по батькові
            score = surname_score + sum(others)
            if best is None or score > best[1]:
                best = (person, score)
        return best

    def line_match(self, surname_box, surname_word, following):
        """(Person, оцінка) чи None для ПІБ одним рядком: following - два
        наступні праворуч слова того самого рядка [(OcrBox, fold_word)].
        Оцінка - сума збігів трьох частин ПІБ (до 3)."""
        if len(surname_word) < 3 or len(following) < 2:
            return None
        (_name_box, name_word), (_patronymic_box, patronymic_word) = following
        surname_ratio = _UNSURE_SURNAME_RATIO if surname_box.score < _UNSURE_WORD_SCORE else _SURNAME_RATIO
        best = None
        for person in self._by_name_letter.get(name_word[:1], ()):
            name, patronymic = person.parts[1], person.parts[2]
            if abs(len(name) - len(name_word)) > 2 or abs(len(patronymic) - len(patronymic_word)) > 2:
                continue
            name_score = ratio(name_word, name)
            patronymic_score = ratio(patronymic_word, patronymic) if name_score >= _LINE_NAME_RATIO else 0.0
            if patronymic_score < _LINE_NAME_RATIO:
                continue
            surname_score = ratio(surname_word, person.parts[0])
            if surname_score < surname_ratio:
                continue
            score = surname_score + name_score + patronymic_score
            if best is None or score > best[1]:
                best = (person, score)
        return best

    def find_in_words(self, words):
        """[(Person, OcrBox прізвища, оцінка)] - усі люди серед words (OcrBox
        однієї сторінки). Ім'я й по батькові шукаються поруч з прізвищем: до
        _NEAR_LINES висоти рядка по вертикалі й _NEAR_WIDTH - по горизонталі
        (ПІБ у клітинці буває у два рядки), або одразу за ним у тому самому
        рядку (line_match)."""
        folded = [(box, fold_word(box.text)) for box in words]
        found = {}
        for box, word in folded:
            if len(word) < 3:
                continue
            near = [(other, other_word) for other, other_word in folded
                    if other is not box and abs(other.cy - box.cy) <= _NEAR_LINES * box.height
                    and abs(other.cx - box.cx) <= _NEAR_WIDTH * box.height]
            following = sorted(((other, other_word) for other, other_word in near
                                if other.x0 > box.x0 and abs(other.cy - box.cy) <= _SAME_LINE * box.height),
                               key=lambda item: item[0].x0)[:2]
            for match in (self.best_match(word, [other_word for _other, other_word in near]),
                          self.line_match(box, word, following)):
                if match and (match[0].key not in found or found[match[0].key][2] < match[1]):
                    found[match[0].key] = (match[0], box, match[1])
        return list(found.values())

    def mentioned_in_words(self, person, words):
        """Чи є person серед words (без вимог до дати поруч)."""
        return any(found.key == person.key for found, _box, _score in PersonIndex([person]).find_in_words(words))


# ---------------------------------------------------------------- ПІБ у тексті


_TEXT_WORD_RE = re.compile(r"[А-ЯІЇЄҐа-яіїєґA-Za-z'’ʼ-]+")


def text_words(text):
    """Слова тексту у верхньому регістрі без апострофів (для _same_stem)."""
    return [normalize_name(word) for word in _TEXT_WORD_RE.findall(str(text or ""))]


def _same_stem(word, name_word):
    need = max(3, len(name_word) - (3 if len(name_word) >= 8 else 2))
    common = 0
    for left, right in zip(word, name_word):
        if left != right:
            break
        common += 1
    return common >= need


def name_in_words(pib, words):
    """Чи згадано pib у словах тексту в будь-якому відмінку: три слова поспіль
    з тими самими основами або прізвище й ініціали ("ПЕРШИЙ П.П.")."""
    parts = text_words(pib)
    if len(parts) < 3:
        return False
    surname, name, patronymic = parts[0], parts[1], parts[2]
    for index, word in enumerate(words):
        if not _same_stem(word, surname):
            continue
        following = words[index + 1:index + 3]
        if len(following) == 2 and _same_stem(following[0], name) and _same_stem(following[1], patronymic):
            return True
        if following and following[0][:1] == name[:1] and len(following[0]) == 1:
            return True
    return False


def unit_of_file(file_name):
    return file_subdivision(os.path.basename(file_name))


def is_lock_file(path):
    return os.path.basename(path).startswith(_LOCK_PREFIX)
