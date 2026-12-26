"""Щоденний рапорт підрозділу (Word, PDF, скан чи фото): зміни ПРИБУЛИ/ВИБУЛИ -
хто, коли, куди чи звідки.

Рапорти підрозділів мають ту саму будову, що й рапорт батальйону: розділи
"1. ПРИБУЛИ до складу...", "2. ВИБУЛИ зі складу...", під кожним таблиця
№ | Звання | Посада | ПІБ | Дата | Куди/звідки, або "змін не відбулося".
Розділ буває названо й інакше - "1. ПРИБУТТЯ в склад...", "ВИБУТТЯ з
складу...", "2. ВИБУВ з пункту..." (section_direction), а дат у таблиці - дві,
"Дата вибуття" і "Дата прибуття": дата зміни - з колонки, яка відповідає
розділу (реальні рапорти 19.12 і 24.12.2026: "не знайдено розділів
ПРИБУЛИ/ВИБУЛИ", хоч людина в таблиці була).

Текст (Word, PDF з Word) читається таблицями: колонки - за заголовком, розділ
- останній рядок тексту з ПРИБУЛИ/ВИБУЛИ перед таблицею, таблиця без
заголовка на новій сторінці - продовження попередньої.

Скан і фото читаються через OCR (content/ocr_engine.py): людина - лише з
відомих (unit_documents.PersonIndex), і лише якщо в тому самому рядку є дата
- так підпис командира внизу не стає зміною. Рядок з датою під розділом, де
людину не впізнано (напр. щойно прибулий, якого ще ніде немає), іде в
manual_rows - "перевірте вручну". Рядок вище першого розділу - теж зміна:
заголовок над ним розпізнавання пропустило (реальний скан 11.12.2026: людина
мовчки зникала), і напрямок тоді - за колонкою дати.

Розділ "Поза межами складу сил та засобів ...:" - не таблиця, а вільний
текст, абзац на людину: "<ПІБ> 17.12.2026 вибув у відпустку для лікування
...". Зміна абзацу - людина (у тексті - _freeform_name, на скані - з
відомих), перша дата і що сталося (текст після дати до коми чи крапки);
інші дати абзацу (напр. дата висновку ВЛК) зміною не стають. На скані абзац
починається рядком з відступом. Абзац з датою, де людину не знайдено, - у
manual_rows (реальний випадок 18.12.2026: рапорт, фото в Word, лише з цього
розділу, був "не перевірено: на скані не знайдено розділів ПРИБУЛИ/ВИБУЛИ")."""

import os
import re
from collections import Counter
from dataclasses import dataclass, field
import datetime

from content.daily_report_reader import _NAME_RE, _freeform_name
from content.ocr_engine import OcrBox, fold, fold_word
from content.unit_documents import (
    NO_CHANGES_RE,
    SCAN_METHOD,
    PersonIndex,
    is_personal_report,
    make_person,
    name_in_words,
    ratio,
    read_document,
    text_words,
    unit_of_file,
)

ARRIVED, LEFT = "прибув", "вибув"
# Розділ множиною (після fold) - будь-де в рядку: "1. ПРИБУЛИ до складу ...".
_SECTION_PLURAL_RE = re.compile(r"(?P<arrived>прибул)|вибул|\bубул")
# Розділ іменником чи одниною - "1. ПРИБУТТЯ в склад сил ...", "2. ВИБУВ з
# пункту ...". Ті самі слова є в шапці таблиці ("Дата прибуття", на скані й
# окремим рядком "вибуття"), у клітинці місця й у вільному тексті ("вибув з
# пункту ..."), тож заголовок - перше слово рядка з двома ознаками з трьох:
# номер, великі літери, далі "складу"/"пункту" чи ":" у кінці.
_SECTION_START_RE = re.compile(
    r"\W*(?P<number>\d{1,2}\W*|[IVXІХl]{1,4}\W+)?(?P<word>[^\W\d_]+)(?P<rest>.*)", re.DOTALL)
_SECTION_REST_RE = re.compile(r"склад|пункт|:\s*$")
_SINGULAR = {"прибув": ARRIVED, "вибув": LEFT, "убув": LEFT}
# Шапка таблиці ("Звідки прибули", "№ | Звання | ..."), а не заголовок; "Тут
# вказуєте, звідки вони прибули" - підказка шаблону, вона - як заголовок.
_TABLE_HEADER_RE = re.compile(r"призвиш|звання|\b(?:куди|звидки)\s+(?:прибу|вибу|убу)")
_DIRECTION_NOUNS = (("прибуття", ARRIVED), ("вибуття", LEFT), ("убуття", LEFT))
# "прибуття" і "вибуття" схожі між собою на 0.8 - береться найкращий збіг; з
# описками OCR ("прибугтя", "ирибугтя") - від 0.75, а "прибув"/"вибув" - до 0.72.
_NOUN_RATIO = 0.75
_NO_CHANGES_RE = NO_CHANGES_RE
_DATE_ANY_RE = re.compile(r"(?<!\d)(\d{1,2})\s?[.,/]\s?(\d{1,2})\s?[.,/]\s?(\d{4}|\d{2})(?!\d)")
_LOOSE_NAME_RE = re.compile(r"[А-ЯІЇЄҐ][А-ЯІЇЄҐа-яіїєґ'’ʼ-]+(?:\s+[А-ЯІЇЄҐ][А-ЯІЇЄҐа-яіїєґ'’ʼ-]+){1,3}")
_SIGNATURE_WORDS = ("пидпис",)
# Розділ вільного тексту (після fold) і що його закінчує: підпис ("Командир
# ...", "ТВО командира ...", "в.о. ...") чи наступний розділ.
_FREEFORM_RE = re.compile(r"поза\s+межами")
_FREEFORM_END_RE = re.compile(
    r"^\W*(?:командир|т\.?\s?в\.?\s?о|в\.\s?о|врио|тимчасово\s+виконуюч\w*)(?![а-я])|пидпис|з\s+повагою")
# Дата самої зміни в абзаці - та, після якої дія ("17.12.2026 вибув у
# відпустку"), а не, напр., дата висновку ВЛК (після fold).
_ACTION_AFTER_DATE_RE = re.compile(
    r"^\W*(?:р\.|року)?\W*(?:вибу|прибу|убу|госпитализ|направлен|переведен|поверну|самовильно|загину|помер|зник)")
_DESCRIPTION_LIMIT = 120
# Слова одного рядка таблиці скану: дата - не далі за стільки висот від
# прізвища; шапка - до _HEADER_BAND висоти нижче за слово "прибуття"; одного
# рядка тексту - до _SAME_LINE висоти; проміжок між словами - до _WORD_GAP.
_ROW_BAND = 2.0
_HEADER_BAND = 0.75
_SAME_LINE = 0.6
_WORD_GAP = 0.6
_PAGE_OFFSET = 100000

UNIT_FROM_FILE_NAME = "назва файлу"
UNIT_FROM_PEOPLE = "за людьми з рапорту"


@dataclass
class UnitChange:
    """Одна зміна з рапорту підрозділу. section - заголовок розділу
    (ПРИБУЛИ/ВИБУЛИ ...), direction - ARRIVED чи LEFT ("" - невідомо: розділ
    "Поза межами ..."), heading - підзаголовок над таблицею, якщо є."""
    pib: str
    key: str
    rank: str = ""
    section: str = ""
    heading: str = ""
    date: datetime.date | None = None
    date_text: str = ""
    place: str = ""
    from_ocr: bool = False
    # Інші дати абзацу вільного тексту (напр. дата ВЛК перед відпусткою) чи
    # рядка з двома датами, де не відомо, котра з них дата зміни: подія
    # рапорту батальйону на будь-яку з них - теж не розбіжність.
    extra_dates: tuple = ()
    direction: str = ""


@dataclass
class UnitReport:
    path: str
    unit: str = None
    unit_source: str = ""
    method: str = ""
    changes: list = field(default_factory=list)
    manual_rows: list = field(default_factory=list)
    sections_found: bool = False
    no_changes: bool = False
    reason: str = ""
    content: object = None

    @property
    def file_name(self):
        return os.path.basename(self.path)

    @property
    def is_read(self):
        """Чи рапорт прочитано настільки, щоб звіряти й у зворотний бік: є
        зміни, розділи ПРИБУЛИ/ВИБУЛИ чи "змін не відбулося"."""
        return bool(self.method) and (bool(self.changes) or self.sections_found or self.no_changes)

    def mentions(self, pib):
        """Чи згадано людину pib у рапорті (будь-де, у будь-якому відмінку;
        на скані - нечітко, серед розпізнаних слів)."""
        if any(change.key and change.key == make_person_key(pib) for change in self.changes):
            return True
        if self.content is None:
            return False
        if self.content.blocks and name_in_words(pib, text_words(self.content.text)):
            return True
        person = make_person(pib)
        if person is None:
            return False
        index = PersonIndex([person])
        return any(index.find_in_words(page.words) for _number, page in self.content.pages)


def make_person_key(pib):
    person = make_person(pib)
    return person.key if person else None


def _date_matches(text):
    """[(date, як написано, де закінчується)] усіх можливих дат у тексті."""
    found = []
    for match in _DATE_ANY_RE.finditer(str(text or "")):
        day, month, year = (int(part) for part in match.groups())
        if year < 100:
            year += 2000
        try:
            found.append((datetime.date(year, month, day), match.group(0), match.end()))
        except ValueError:
            continue
    return found


def _date_match(text):
    """(date, як написано, де закінчується) першої можливої дати в тексті."""
    found = _date_matches(text)
    return found[0] if found else None


def parse_date(text):
    """(date, як написано) першої дати в тексті: ДД.ММ.РРРР чи ДД.ММ.РР
    (також з комою чи "/"); None - дати немає чи вона неможлива."""
    found = _date_match(text)
    return found[:2] if found else None


def _noun_direction(word):
    """ARRIVED / LEFT слова "прибуття" / "вибуття" (з описками OCR) чи None."""
    folded = fold_word(word)
    score, direction = max((ratio(folded, noun), direction) for noun, direction in _DIRECTION_NOUNS)
    return direction if score >= _NOUN_RATIO else None


def section_direction(text):
    """ARRIVED чи LEFT, якщо рядок text - заголовок розділу змін ("1. ПРИБУЛИ
    до складу ...", "ВИБУТТЯ з складу ...", "2. ВИБУВ з пункту ..."), None - ні."""
    folded = fold(text)
    if _TABLE_HEADER_RE.search(folded):
        return None
    plural = _SECTION_PLURAL_RE.search(folded)
    if plural:
        return ARRIVED if plural["arrived"] else LEFT
    start = _SECTION_START_RE.match(str(text or ""))
    if not start:
        return None
    word = start["word"]
    signs = (start["number"], sum(map(str.isupper, word)) * 2 > len(word), _SECTION_REST_RE.search(fold(start["rest"])))
    if sum(map(bool, signs)) < 2:
        return None
    return _SINGULAR.get(fold(word)) or _noun_direction(word)


# ---------------------------------------------------------------- вільний текст


def _is_freeform_heading(text):
    """Заголовок розділу "Поза межами ...": без дати (абзац про людину, де
    трапилось "поза межами", - не заголовок)."""
    return bool(_FREEFORM_RE.search(fold(text))) and not _DATE_ANY_RE.search(text)


def _description(text, start):
    """Що сталося: текст після дати до коми чи кінця речення."""
    rest = " ".join(text[start:].split())
    end = re.search(r",|;|\.(?=\s|$)", rest)
    rest = rest[:end.start()] if end else rest
    if len(rest) > _DESCRIPTION_LIMIT:
        rest = rest[:_DESCRIPTION_LIMIT].rsplit(" ", 1)[0] + "…"
    return rest.strip(" -–—")


def _freeform_change(text, section, person=None, from_ocr=False):
    """UnitChange абзацу вільного тексту: людина (на скані - лише відома,
    person; у тексті - _freeform_name), дата зміни (_ACTION_AFTER_DATE_RE,
    інакше перша) й що сталося; None - немає людини чи дати."""
    dates = _date_matches(text)
    if not dates:
        return None
    found = next((item for item in dates if _ACTION_AFTER_DATE_RE.search(fold(text[item[2]:item[2] + 60]))),
                 dates[0])
    if person is not None:
        pib, key, rank = person.pib, person.key, person.rank or ""
    elif from_ocr:
        return None
    else:
        match = _freeform_name(text)
        if not match:
            return None
        pib = " ".join(match.group(0).split()[:3])
        key, rank = make_person_key(pib) or "", ""
    return UnitChange(pib=pib, key=key, rank=rank, section=section, date=found[0], date_text=found[1],
                      place=_description(text, found[2]), from_ocr=from_ocr,
                      extra_dates=tuple(sorted({item[0] for item in dates} - {found[0]})))


def _add_freeform_paragraph(report, text, section, person=None, from_ocr=False):
    """Абзац вільного тексту: зміна; "без змін" - ознака рапорту без змін;
    абзац з датою, де людину не знайдено, - на ручну перевірку; людина без
    дати (напр. "перебуває на лікуванні") - не зміна."""
    if _NO_CHANGES_RE.search(fold(text)):
        report.no_changes = True
        return
    change = _freeform_change(text, section, person, from_ocr)
    if change is not None:
        report.changes.append(change)
    elif parse_date(text):
        report.manual_rows.append(" ".join(text.split())[:300])


# ---------------------------------------------------------------- текст


def _header_columns(row):
    lowered = [str(cell or "").lower() for cell in row]
    pib = next((i for i, text in enumerate(lowered) if "прізвищ" in text or re.search(r"\bпіб\b", text)), None)
    if pib is None:
        return None
    columns = {"pib": pib, "width": len(row)}
    # Усі колонки дат: (номер, ARRIVED/LEFT за "Дата прибуття"/"Дата вибуття" чи None).
    columns["dates"] = [(i, next(filter(None, map(_noun_direction, text.split())), None))
                        for i, text in enumerate(lowered) if "дата" in text]
    columns["rank"] = next((i for i, text in enumerate(lowered) if "звання" in text), None)
    columns["place"] = next((i for i, text in enumerate(lowered) if "куди" in text), None)
    if columns["place"] is None:
        columns["place"] = next((i for i, text in enumerate(lowered) if "звідки" in text), None)
    return columns


def _cell(row, columns, key):
    index = columns.get(key)
    return row[index] if index is not None and index < len(row) and row[index] else ""


def _date_in_row(row, columns, direction):
    """((date, як написано) чи None, інші можливі дати, ARRIVED/LEFT чи "")
    зміни з рядка таблиці. З двох колонок дат - та, що відповідає розділу
    (direction); порожня вона - зміна без дати. Не відомо, котра з них дата
    зміни (розділу не впізнано), - інша дата теж можлива."""
    cells = [(kind, parse_date(row[index] if index < len(row) else "")) for index, kind in columns["dates"]]
    if len(cells) < 2:
        kind, parsed = cells[0] if cells else (None, None)
        return parsed or parse_date(" ".join(cell for cell in row if cell)), (), direction or kind or ""
    own = [parsed for kind, parsed in cells if direction and kind == direction]
    if own:
        return own[0], (), direction
    found = [parsed for _kind, parsed in sorted(cells, key=lambda cell: cell[0] is not None) if parsed]
    return found[0] if found else None, tuple(parsed[0] for parsed in found[1:]), direction or ""


def _name_in_cell(text):
    match = _NAME_RE.search(text) or _LOOSE_NAME_RE.search(text)
    if not match:
        return None
    words = match.group(0).split()
    return " ".join(words[:3]) if len(words) >= 3 else None


def _text_changes(blocks, report):
    section, heading, columns, freeform = "", "", None, False
    for kind, value in blocks:
        if kind == "text":
            folded = fold(value)
            if _NO_CHANGES_RE.search(folded):
                report.no_changes = True
            if _is_freeform_heading(value):
                section, heading, freeform = value, "", True
                report.sections_found = True
                continue
            if freeform:
                if _FREEFORM_END_RE.search(folded):
                    freeform = False
                    continue
                # Абзац про людину ("прибула", "вибули" - теж); без дати й з
                # ПРИБУЛИ/ВИБУЛИ - заголовок наступного розділу.
                if parse_date(value) or not section_direction(value):
                    _add_freeform_paragraph(report, value, section)
                    continue
                freeform = False
            if section_direction(value) and not _header_columns([value]):
                section, heading = value, ""
                report.sections_found = True
            elif value.rstrip().endswith(":"):
                heading = value
            continue
        if kind != "table" or not value:
            continue
        start, found = 0, None
        for index, row in enumerate(value):
            found = _header_columns(row)
            if found:
                start = index + 1
                break
        if found is None:
            if columns is None or len(value[0]) != columns["width"]:
                continue
            found = columns
        columns = found
        for row in value[start:]:
            row_text = " ".join(cell for cell in row if cell)
            if _NO_CHANGES_RE.search(fold(row_text)):
                report.no_changes = True
                continue
            if _header_columns(row):
                continue
            pib = _name_in_cell(_cell(row, columns, "pib"))
            if pib is None:
                continue
            parsed, other_dates, direction = _date_in_row(row, columns, section_direction(section))
            report.changes.append(UnitChange(
                pib=pib, key=make_person_key(pib) or "", rank=_cell(row, columns, "rank"), section=section,
                heading=heading, date=parsed[0] if parsed else None, date_text=parsed[1] if parsed else "",
                place=_cell(row, columns, "place"), extra_dates=other_dates, direction=direction,
            ))


# ---------------------------------------------------------------- скан


def _shift(box, offset):
    return OcrBox(box.text, box.x0, box.y0 + offset, box.x1, box.y1 + offset, box.score)


@dataclass(eq=False)
class _ScanDate:
    """Дата на скані (рядок таблиці має щонайменше одну): рамка, дата, як
    написано і слова її сторінки."""
    box: OcrBox
    date: datetime.date
    text: str
    words: list


def _in_column(box, other):
    """Чи стоять рамки одна під одною (перетин по горизонталі)."""
    return box.x0 < other.x1 and other.x0 < box.x1


def _on_line(box, other):
    """Чи стоять рамки в одному рядку тексту."""
    return abs(box.cy - other.cy) <= _SAME_LINE * box.height


def _same_row(found, other):
    """Чи дати (_ScanDate) з одного рядка таблиці: поруч по вертикалі, але не
    одна під одною - то вже різні люди."""
    return abs(found.box.cy - other.box.cy) <= _ROW_BAND * other.box.height and (
        _on_line(found.box, other.box) or not _in_column(found.box, other.box))


def _line_groups(boxes):
    """Рамки по рядках згори донизу, у рядку - зліва направо."""
    groups = []
    for box in sorted(boxes, key=lambda box: (box.cy, box.x0)):
        if groups and abs(box.cy - groups[-1][0].cy) <= 0.5 * min(box.height, groups[-1][0].height):
            groups[-1].append(box)
        else:
            groups.append([box])
    return [sorted(group, key=lambda box: box.x0) for group in groups]


def _physical_lines(page):
    """Рядки сторінки згори донизу: рамки OCR на одній висоті - один рядок
    (y0, y1, x0, текст, висота)."""
    return [(min(box.y0 for box in group), max(box.y1 for box in group), group[0].x0,
             " ".join(box.text for box in group), group[0].height) for group in _line_groups(page.lines)]


def _lines_text(boxes):
    """Текст рамок однієї клітинки: рядок за рядком."""
    return " ".join(box.text for line in _line_groups(boxes) for box in line)


def _cells_text(words):
    """Текст рядка таблиці, як його читають: клітинка за клітинкою. Клітинка -
    слова, які стоять одне під одним чи поруч (між колонками проміжок більший,
    ніж між словами)."""
    cells = []  # [правий край, [слова]]
    for word in sorted(words, key=lambda word: word.x0):
        if cells and word.x0 < cells[-1][0] + _WORD_GAP * word.height:
            cells[-1][0] = max(cells[-1][0], word.x1)
            cells[-1][1].append(word)
        else:
            cells.append([word.x1, [word]])
    return " ".join(_lines_text(cell) for _right, cell in cells)


def _ends_freeform(text):
    folded = fold(text)
    return (_is_freeform_heading(text) or _FREEFORM_END_RE.search(folded) is not None
            or (section_direction(text) is not None and not _DATE_ANY_RE.search(text)))


def _freeform_paragraphs(lines):
    """Абзаци рядків зони вільного тексту: новий абзац - рядок з відступом;
    якщо відступів немає зовсім - після рядка, що закінчується крапкою."""
    if not lines:
        return []
    left = min(line[2] for line in lines)
    indented = [line[2] - left > 0.8 * line[4] for line in lines]
    paragraphs = []
    for number, line in enumerate(lines):
        new = indented[number] if any(indented) else (number > 0 and lines[number - 1][3].rstrip().endswith("."))
        if new or not paragraphs:
            paragraphs.append([])
        paragraphs[-1].append(line)
    return paragraphs


def _freeform_zones(pages):
    """Зони розділу "Поза межами ..." на сторінках: [(номер сторінки, текст
    заголовка, y0, y1, [рядки])]. Розділ, не закінчений на сторінці, триває
    з початку наступної."""
    zones = []
    open_zone = None
    for page_number, page in pages:
        if open_zone is not None:
            open_zone = [page_number, open_zone[1], 0, page.height, []]
            zones.append(open_zone)
        for line in _physical_lines(page):
            y0, _y1, _x0, text, _height = line
            if _is_freeform_heading(text):
                if open_zone is not None:
                    open_zone[3] = y0
                open_zone = [page_number, text, y0, page.height, []]
                zones.append(open_zone)
            elif open_zone is not None and _ends_freeform(text):
                open_zone[3] = y0
                open_zone = None
            elif open_zone is not None:
                open_zone[4].append(line)
    return zones


def _ocr_freeform(pages, index, report):
    """Розділ "Поза межами ..." на скані (див. на початку модуля). Повертає
    [(y0, y1)] його зон (у координатах зі зсувом _PAGE_OFFSET), щоб розбір
    таблиць їх не чіпав."""
    zones = _freeform_zones(pages)
    if zones:
        report.sections_found = True
    hits_by_page = {number: index.find_in_words(page.words) for number, page in pages
                    if any(zone[0] == number for zone in zones)}
    for page_number, section, _y0, _y1, lines in zones:
        for paragraph in _freeform_paragraphs(lines):
            top, bottom = paragraph[0][0], paragraph[-1][1]
            inside = [hit for hit in hits_by_page[page_number] if top <= hit[1].cy <= bottom]
            # Одна людина на абзац - найкращий збіг.
            best = max(inside, key=lambda hit: (hit[2], -hit[1].cy)) if inside else None
            _add_freeform_paragraph(report, " ".join(line[3] for line in paragraph), section,
                                    best[0] if best else None, from_ocr=True)
    return [(number * _PAGE_OFFSET + y0, number * _PAGE_OFFSET + y1) for number, _text, y0, y1, _lines in zones]


def _date_headers(words, top, bottom):
    """[(слово, ARRIVED/LEFT)] - "прибуття" / "вибуття" шапки таблиці згори
    донизу: від top (заголовок розділу) до bottom (рядок людини)."""
    nouns = [(word, _noun_direction(word.text)) for word in words if top < word.cy < bottom]
    return sorted(((word, kind) for word, kind in nouns if kind), key=lambda item: item[0].cy)


def _column_direction(box, headers):
    """ARRIVED / LEFT колонки, де стоїть дата box, - за найближчим над нею
    словом шапки (headers); None - такого слова немає."""
    return next((kind for word, kind in reversed(headers) if _in_column(word, box)), None)


def _row_words(found, dates, headers):
    """Слова рядка таблиці з датою found: не далі _ROW_BAND висот від неї,
    нижче за шапку (headers) і ближчі до неї, ніж до дат сусідніх рядків."""
    box = found.box
    top = headers[-1][0].cy + _HEADER_BAND * headers[-1][0].height if headers else 0
    others = [other.box for other in dates if _in_column(other.box, box) and not _on_line(other.box, box)]
    return [word for word in found.words if word.cy > top and abs(word.cy - box.cy) <= _ROW_BAND * box.height
            and all(abs(word.cy - box.cy) <= abs(word.cy - other.cy) for other in others)]


def _ocr_changes(pages, index, report):
    zones = _ocr_freeform(pages, index, report)
    in_freeform = lambda y: any(start <= y <= end for start, end in zones)  # noqa: E731
    sections = []  # (y, текст розділу)
    dates = []  # _ScanDate
    hits = []  # (Person, OcrBox прізвища, оцінка)
    for page_number, page in pages:
        offset = page_number * _PAGE_OFFSET
        words = [_shift(word, offset) for word in page.words]
        for y0, y1, _x0, text, _height in _physical_lines(page):
            y = (y0 + y1) / 2 + offset
            if in_freeform(y):
                continue  # абзаци "Поза межами ..." - уже розібрано
            if section_direction(text):
                sections.append((y, text))
                report.sections_found = True
            if _NO_CHANGES_RE.search(fold(text)):
                report.no_changes = True
        for word in words:
            parsed = parse_date(word.text)
            if (parsed and not in_freeform(word.cy)
                    and not any(abs(word.cy - y) <= word.height for y, _text in sections)):
                dates.append(_ScanDate(word, parsed[0], parsed[1], words))
        for person, box, score in index.find_in_words(page.words):
            shifted = _shift(box, offset)
            if not in_freeform(shifted.cy):
                hits.append((person, shifted, score))
    first = min([y for y, _text in sections] + [start for start, _end in zones], default=None)

    def section_above(y):
        """(y, текст) розділу, під яким рядок; (0, "") - рядок вище першого
        (заголовок над ним пропущено); None - розділів немає чи це вже після
        "Поза межами ..." (підпис)."""
        above = [section for section in sections if section[0] < y]
        if above:
            return max(above)
        return (0, "") if first is not None and y < first else None

    used = set()
    by_date = {}  # _ScanDate -> (оцінка, UnitChange)
    for person, box, score in sorted(hits, key=lambda hit: hit[1].cy):
        section = section_above(box.cy)
        near = [found for found in dates if abs(found.box.cy - box.cy) <= _ROW_BAND * box.height]
        if section is None or not near:
            continue  # підпис, звернення чи згадка без дати - не зміна
        top, section_text = section
        headers = _date_headers(near[0].words, top, box.cy)
        kinds = {found: _column_direction(found.box, headers) for found in near}
        direction = section_direction(section_text)
        if direction is None and len(set(kinds.values()) - {None}) == 1:
            [direction] = set(kinds.values()) - {None}  # заголовок пропущено, а колонка дати одна
        # З дат рядка - та, чия колонка відповідає розділу. Колонка є, а дати в
        # ній не прочитано - зміна без дати; не відомо, котра це колонка, -
        # найближча дата, а решта теж можливі: інакше зміна мовчки не звірялась би.
        own = [found for found in near if direction and kinds[found] == direction]
        unread = not own and direction in [kind for _word, kind in headers]
        chosen = min(own or near, key=lambda found: (abs(found.box.cy - box.cy), found.box.x0))
        row_dates = [found for found in dates if _same_row(found, chosen)]
        used.update(row_dates)
        columns = [found.box for found in row_dates if _column_direction(found.box, headers)]
        place = _lines_text(word for word in _row_words(chosen, dates, headers)
                            if word.x0 > chosen.box.x1 and word not in columns)
        change = UnitChange(
            pib=person.pib, key=person.key, rank=person.rank or "", section=section_text,
            date=None if unread else chosen.date, date_text="" if unread else chosen.text, place=place, from_ocr=True,
            extra_dates=() if own or unread else tuple(sorted({found.date for found in row_dates} - {chosen.date})),
            direction=direction or "",
        )
        # Рядок таблиці - одна людина: з кількох на ту саму дату - найкращий
        # збіг (решта - слова місця чи сусіднього рядка, схожі на ПІБ).
        if chosen not in by_date or by_date[chosen][0] < score:
            by_date[chosen] = (score, change)
    report.changes.extend(change for _score, change in by_date.values())  # згори донизу

    listed = []
    for found in dates:
        section = section_above(found.box.cy)
        if found in used or section is None or any(_same_row(found, other) for other in listed):
            continue
        headers = _date_headers(found.words, section[0], found.box.cy)
        if not section[1] and not _column_direction(found.box, headers):
            continue  # вище першого розділу - лише дата з таблиці, а не зі вступу рапорту
        text = _cells_text(_row_words(found, dates, headers))
        if any(marker in fold(text) for marker in _SIGNATURE_WORDS) or _NO_CHANGES_RE.search(fold(text)):
            continue
        listed.append(found)
        report.manual_rows.append(text)


# ---------------------------------------------------------------- рапорт


def _unit_by_people(report, people_by_key):
    units = Counter(people_by_key[change.key].unit for change in report.changes
                    if change.key in people_by_key and people_by_key[change.key].unit)
    if not units:
        return None
    unit, count = units.most_common(1)[0]
    return unit if count * 2 > sum(units.values()) else None


def read_unit_report(path, people, cache_dir=None):
    """UnitReport файлу path. people - кандидати для сканів
    (unit_documents.Person: ОБЛІК, БЧС, рапорт батальйону)."""
    report = UnitReport(path)
    content = read_document(path, cache_dir=cache_dir)
    report.content = content
    report.method = content.method
    report.reason = content.reason
    if content.blocks:
        _text_changes(content.blocks, report)
    if content.pages:
        _ocr_changes(content.pages, PersonIndex(people), report)
    # Фраза буває розірвана між рядками ("...за добу руху особового складу" /
    # "взводу не відбулося.") - тож ще раз по всьому тексту.
    if _NO_CHANGES_RE.search(fold(content.text)):
        report.no_changes = True

    people_by_key = {person.key: person for person in people}
    report.unit = unit_of_file(path)
    if report.unit:
        report.unit_source = UNIT_FROM_FILE_NAME
    else:
        report.unit = _unit_by_people(report, people_by_key)
        report.unit_source = UNIT_FROM_PEOPLE if report.unit else ""
    if report.method and not report.is_read and not report.reason:
        if is_personal_report(content.text):
            report.reason = "це особистий рапорт військовослужбовця, а не щоденний рапорт підрозділу"
        else:
            report.reason = ("не знайдено розділів ПРИБУЛИ/ВИБУЛИ" if report.method != SCAN_METHOD
                             else "на скані не знайдено розділів ПРИБУЛИ/ВИБУЛИ")
    return report


def report_files(directory):
    """Файли рапортів теки дати (без тимчасових файлів Word і теки кешу)."""
    if not os.path.isdir(directory):
        return []
    return sorted(
        os.path.join(directory, name) for name in os.listdir(directory)
        if os.path.isfile(os.path.join(directory, name)) and not name.startswith(("~$", "."))
    )


def is_ocr_row(change):
    return change.from_ocr


def folded_surname(pib):
    words = str(pib or "").split()
    return fold_word(words[0]) if words else ""
