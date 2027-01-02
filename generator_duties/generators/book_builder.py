"""Книга обов'язків - однакова за будовою для функціональних і посадових
(за отриманим зразком): обкладинка → ЗМІСТ → витяг зі Статуту → Положення →
блок на кожну унікальну посаду → підпис комбата → лист ознайомлення (усі
слоти штату по порядку) → підпис → ліхтарик (останній аркуш).

Номер сторінки - посередині верхнього колонтитула на всіх сторінках, крім
титулів і аркуша з ліхтариком: це три розділи Word зі спільною нумерацією,
тож номер угорі сторінки - той самий, що й у ЗМІСТі.

Оформлення власне (Times New Roman 14, поля як у зразку), а не скопійоване
зі зразка: у ньому десятки різних стилів і нумерацій з різних джерел.
Рядки ЗМІСТу - текст + поле PAGEREF на закладку заголовка: номери сторінок
рахує Word (generators/word_finalize.py)."""
import re
from dataclasses import dataclass, field

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Cm, Pt

from constants import SECTION_DUTIES, SECTION_GENERAL, SECTION_HEADINGS, SECTIONS, TO_FILL
from generators.cover import add_covers
from generators.lantern import add_lantern
from utils.docx_utils import (
    add_bookmark, add_page_numbers, add_paragraph_with_style, add_table, add_toc_entry, set_base_font, set_page,
    start_section, text_width,
)

# Відстань від верхнього краю аркуша до номера сторінки і до тексту під ним.
PAGE_NUMBER_TOP_CM = 1.0
TEXT_TOP_CM = 1.7
INDENT_CM = 1.25
LIST_COLUMNS = ("№ з/п", "ВОС посади", "Посада", "Звання", "ПІБ", "Підпис в/с", "Примітка")
# Звання, прізвища й коди ВОС мають уміщатися в колонку цілим словом (Word
# ламає задовге посередині), тому й поля клітинок вужчі за звичайні 0,19 см.
# Разом - ширина тексту (17 см) і поля крайніх клітинок: текст таблиці стоїть
# рівно з текстом сторінки.
LIST_WIDTHS_CM = (1.1, 2.0, 4.1, 2.15, 3.65, 2.05, 2.15)
LIST_SIDE_MARGIN_CM = 0.1
LIST_FONT_SIZE = 12
# Рядок листа ознайомлення не нижчий за це - щоб було де розписатися.
LIST_ROW_HEIGHT_CM = 0.8
BLANK = "____________"
_ALREADY_LISTED_RE = re.compile(r"^([-–—•]|\d+[.)])")


@dataclass
class Signer:
    position: str = ""
    rank: str = ""
    name: str = ""


@dataclass
class BookInput:
    spec: dict
    year: int
    unit: dict
    signer: Signer
    positions: list
    duties: object
    extract: list = field(default_factory=list)
    regulation: list = field(default_factory=list)
    blank_rows: int = 0
    # Хто затверджує (налаштування → «Затвердження»): position, rank, name, date.
    approver: dict = field(default_factory=dict)
    # Рядки ліхтарика (generators/lantern.lantern_lines); [] - аркуша з ним немає.
    lantern: list = field(default_factory=list)


@dataclass
class BookReview:
    to_fill: list = field(default_factory=list)
    missing: list = field(default_factory=list)
    without_vos: list = field(default_factory=list)


def _title_case_first_word(text):
    words = text.split(" ", 1)
    if words and words[0].isupper():
        words[0] = words[0][:1] + words[0][1:].lower()
    return " ".join(words)


def _specs_title(specs):
    """Заголовок вставленого документа для ЗМІСТу: перші центровані абзаци
    ("ПОЛОЖЕННЯ" + "про …") або перший абзац."""
    leading = []
    for spec in specs:
        if not spec.center:
            break
        leading.append(spec.text)
    return _title_case_first_word(" ".join(leading) if leading else specs[0].text)


def _bullet(text):
    return text if _ALREADY_LISTED_RE.match(text) else f"– {text}"


class _Bookmarks:
    def __init__(self):
        self.count = 0

    def next(self):
        self.count += 1
        return f"_RefDuty{self.count}", self.count


def _heading(doc, text, bookmarks, space_before=0):
    """Заголовок частини книги (посади, витягу, листа) - з нової сторінки: як
    властивість самого заголовка, а не окремий абзац з розривом, який після
    заповненої сторінки дав би порожню."""
    paragraph = add_paragraph_with_style(doc, text, bold=True, alignment=WD_ALIGN_PARAGRAPH.CENTER, heading_level=2,
                                         keep_with_next=True)
    paragraph.paragraph_format.space_before = Pt(space_before)
    paragraph.paragraph_format.page_break_before = True
    name, bookmark_id = bookmarks
    add_bookmark(paragraph, name, bookmark_id)
    return paragraph


def _write_specs(doc, specs, bookmark):
    _heading(doc, specs[0].text, bookmark)
    for spec in specs[1:]:
        if spec.center:
            add_paragraph_with_style(doc, spec.text, bold=spec.bold, alignment=WD_ALIGN_PARAGRAPH.CENTER)
        else:
            text = _bullet(spec.text) if spec.listed else spec.text
            add_paragraph_with_style(doc, text, bold=spec.bold, first_line_indent_cm=INDENT_CM)


def _write_position(doc, position, duties, bookmark, review):
    _heading(doc, position.title, bookmark)
    if position.vos_codes:
        add_paragraph_with_style(doc, f"ВОС {', '.join(position.vos_codes)}", bold=True,
                                 alignment=WD_ALIGN_PARAGRAPH.CENTER, keep_with_next=True)
    else:
        review.without_vos.append(position.title)
    if not duties.has_position(position.key):
        review.missing.append(position.title)
    items_by_section = duties.for_position(position.key)
    for section in SECTIONS:
        items = items_by_section.get(section) or ([TO_FILL] if section == SECTION_DUTIES else [])
        if not items:
            continue
        add_paragraph_with_style(doc, SECTION_HEADINGS[section].format(position=position.title), bold=True,
                                 first_line_indent_cm=INDENT_CM, keep_with_next=True)
        for text in items:
            to_fill = text.strip().upper() == TO_FILL
            if to_fill:
                if position.title not in review.to_fill:
                    review.to_fill.append(position.title)
                text = f"{TO_FILL}: {section.lower()}"
            else:
                text = text.replace("{посада}", position.title)
                if section != SECTION_GENERAL:
                    text = _bullet(text)
            add_paragraph_with_style(doc, text, first_line_indent_cm=INDENT_CM, highlight=to_fill)


def _signature(doc, signer):
    add_paragraph_with_style(doc, "")
    add_paragraph_with_style(doc, signer.position or "Командир батальйону")
    add_paragraph_with_style(doc, f"{signer.rank or BLANK}\t{signer.name or BLANK}", tab_width=text_width(doc))


def _familiarization(doc, book, bookmark):
    _heading(doc, book.spec["list_title"], bookmark)
    add_paragraph_with_style(doc, "")
    slots = sorted((slot for position in book.positions for slot in position.slots), key=lambda slot: slot.row)
    rows = [(i, slot.vos, slot.display or slot.position, slot.rank, slot.pib, "", "")
            for i, slot in enumerate(slots, start=1)]
    # Порожні рядки - для в/с, що прийдуть пізніше (переміщення, донабір).
    rows += [(i,) for i in range(len(slots) + 1, len(slots) + book.blank_rows + 1)]
    add_table(doc, LIST_COLUMNS, rows, LIST_WIDTHS_CM, font_size=LIST_FONT_SIZE, min_row_height_cm=LIST_ROW_HEIGHT_CM,
              side_margin_cm=LIST_SIDE_MARGIN_CM)


def _start_numbered_pages(doc):
    """Розділ після титулів (усе, крім них і ліхтарика) - з номером сторінки вгорі."""
    section = start_section(doc)
    section.header_distance = Cm(PAGE_NUMBER_TOP_CM)
    section.top_margin = Cm(TEXT_TOP_CM)
    add_page_numbers(section)


# Відносний час частин книги - для індикатора поступу (заміряно на штаті ~700
# посад: посада ≈ 1, рядок ЗМІСТу ≈ 0.13, рядок листа ознайомлення ≈ 0.12,
# витяг зі Статуту чи Положення ≈ 4).
_TOC_ENTRY_WEIGHT = 0.13
_SPECS_WEIGHT = 4
_LIST_ROW_WEIGHT = 0.12


def _part_weight(kind, book):
    if kind == "position":
        return 1
    if kind == "list":
        return _LIST_ROW_WEIGHT * (sum(len(position.slots) for position in book.positions) + book.blank_rows)
    return _SPECS_WEIGHT


def build_book(book, on_progress=None):
    """→ (Document, BookReview). on_progress(частка 0…1) - після ЗМІСТу й
    кожної частини книги."""
    report = on_progress or (lambda share: None)
    doc = Document()
    set_page(doc, top=Cm(1.0), bottom=Cm(1.5), left=Cm(2.5), right=Cm(1.5))
    set_base_font(doc)
    review = BookReview()
    bookmarks = _Bookmarks()

    # Закладки й рядки ЗМІСТу - наперед, бо ЗМІСТ стоїть перед розділами.
    parts = []
    if book.extract:
        parts.append(("extract", book.extract, _specs_title(book.extract)))
    if book.regulation:
        parts.append(("regulation", book.regulation, _specs_title(book.regulation)))
    for position in book.positions:
        title = position.title + (f" ВОС {', '.join(position.vos_codes)}" if position.vos_codes else "")
        parts.append(("position", position, title))
    parts.append(("list", None, book.spec["list_title"]))
    marks = [bookmarks.next() for _ in parts]

    add_covers(doc, book)
    _start_numbered_pages(doc)
    add_paragraph_with_style(doc, "ЗМІСТ", bold=True, alignment=WD_ALIGN_PARAGRAPH.CENTER)
    add_paragraph_with_style(doc, "")
    for number, ((_, _, title), (name, _)) in enumerate(zip(parts, marks), start=1):
        add_toc_entry(doc, f"{number}. {title}", name)
    weights = [_part_weight(kind, book) for kind, _, _ in parts]
    done = _TOC_ENTRY_WEIGHT * len(parts)
    total = done + sum(weights)
    report(done / total)

    for (kind, payload, _), mark, weight in zip(parts, marks, weights):
        if kind in ("extract", "regulation"):
            _write_specs(doc, payload, mark)
        elif kind == "position":
            _write_position(doc, payload, book.duties, mark, review)
        else:
            _signature(doc, book.signer)
            _familiarization(doc, book, mark)
            _signature(doc, book.signer)
        done += weight
        report(done / total)
    if book.lantern:
        add_lantern(doc, book.lantern)
    return doc, review
