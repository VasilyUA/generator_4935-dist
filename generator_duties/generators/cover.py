"""Титульні аркуші книги - як у зразку, два, кожен на своїй сторінці:
обкладинка і титул із «ЗАТВЕРДЖУЮ» (лише якщо в налаштуваннях задано, хто
затверджує). На обох - подвійна рамка на всю сторінку, герб, «Міністерство
оборони України», військова частина, назва книги, населений пункт і рік
унизу. Розміри й проміжки - зі зразка.

Рамка - таблиця з одного стовпця і трьох рядків заданої висоти (верх,
середина, низ) без ліній між рядками: так назва й рік стоять на своїх
місцях, скільки б рядків не було вгорі. Таблиця не
«плаваюча» (у зразку - плаваюча): так вона не наїжджає на наступний текст.
Після останньої рамки додається лише абзац в 1 пт із розривом розділу (титули -
окремий розділ: на них немає номера сторінки) - він уміщується під рамкою, тож
порожньої сторінки за титулом не буває."""
import os
import re

from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_ROW_HEIGHT_RULE
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

from constants import EMBLEM_FILE_NAME
from content.docx_text import clean_text
from utils.docx_utils import add_paragraph_with_style

COVER_FONT_SIZE = 16
APPROVAL_FONT_SIZE = 14
COVER_LINE_SPACING = 1.5
MINISTRY = "Міністерство оборони України"
APPROVE_WORD = "ЗАТВЕРДЖУЮ"
REGULATION_PREFIX = "Положення про"

# Рамка (як у зразку): 18,4 × 25,35 см, посередині поля тексту, а не сторінки
# (ліворуч, де зшивають, лишається більше місця), верх - за 1,94 см від краю
# аркуша. Рядки - верх (герб, частина, «ЗАТВЕРДЖУЮ»), середина (назва), низ
# (населений пункт, рік). На обкладинці назва вище середини сторінки, на
# титулі з «ЗАТВЕРДЖУЮ» - посередині (як у зразку).
FRAME_WIDTH_CM = 18.4
FRAME_TOP_CM = 1.94
ROW_HEIGHTS_CM = (5.0, 11.1, 9.25)
APPROVAL_ROW_HEIGHTS_CM = (8.8, 8.2, 8.35)
# Верхній рядок - «не менше»: задовгий блок «ЗАТВЕРДЖУЮ» розсуне рамку, а не
# обріжеться; решта - точно, щоб назва й рік стояли на місці.
ROW_HEIGHT_RULES = (WD_ROW_HEIGHT_RULE.AT_LEAST, WD_ROW_HEIGHT_RULE.EXACTLY, WD_ROW_HEIGHT_RULE.EXACTLY)
CELL_MARGIN_CM = 0.19
EMBLEM_HEIGHT_CM = 1.45
# Проміжки, пт (як у зразку): над гербом, під гербом, між військовою частиною
# і «ЗАТВЕРДЖУЮ».
GAP_ABOVE_EMBLEM_PT = 22
GAP_BELOW_EMBLEM_PT = 8
GAP_ABOVE_APPROVAL_PT = 32
# Блок «ЗАТВЕРДЖУЮ» (як у зразку): рядки - з 8,49 см від лівого краю тексту
# клітинки, перенесена частина рядка - ще на 1 см правіше; ім'я - під правий
# табулятор за 0,5 см до правого краю.
APPROVAL_INDENT_CM = 9.49
APPROVAL_HANGING_CM = 1.0
APPROVAL_NAME_GAP_CM = 0.5
# Подвійна лінія, товста - ззовні з усіх боків (у зразку саме такі пари).
_FRAME_BORDERS = (("top", "thinThickSmallGap"), ("left", "thinThickSmallGap"),
                  ("bottom", "thickThinSmallGap"), ("right", "thickThinSmallGap"))
_FRAME_BORDER_SIZE = "24"  # у восьмих пункта: 3 пт
_TWIPS_PER_CM = 567


def battalion_nominative(genitive):
    """"1 батальйону X" → "1 батальйон X" (для "Положення про …")."""
    return re.sub(r"(?i)\bбатальйону\b", "батальйон", clean_text(genitive), count=1)


def title_lines(spec, unit, with_regulation):
    """Рядки назви книги на титулі."""
    duties = spec["cover_duties"]
    genitive = clean_text(unit.get("BATTALION_GENITIVE", ""))
    unit_genitive = clean_text(unit.get("MILITARY_UNIT_GENITIVE", ""))
    if with_regulation and genitive:
        lines = [f"{REGULATION_PREFIX} {battalion_nominative(genitive)}", f"та {duties}"]
    else:
        lines = [duties[:1].upper() + duties[1:]]
    return lines + [line for line in (genitive, unit_genitive) if line]


def approval_lines(approver, year):
    """Блок «ЗАТВЕРДЖУЮ»: [рядок, …], рядок звання й імені - кортеж; без
    посади, звання й імені - [] (блоку немає). Дату «авто» вписують від руки,
    разом з останньою цифрою року: книгу затверджують і наприкінці попереднього."""
    position, rank, name = (clean_text((approver or {}).get(key, "")) for key in ("position", "rank", "name"))
    if not (position or rank or name):
        return []
    date = clean_text((approver or {}).get("date", "")) or f"__.__.{str(year)[:-1]}_"
    lines = [APPROVE_WORD]
    if position:
        lines.append(position)
    if rank or name:
        lines.append((rank, name))
    return lines + [date]


def _twips(cm):
    return str(int(round(cm * _TWIPS_PER_CM)))


def _set(parent, tag, **attributes):
    element = parent.find(qn(tag))
    if element is None:
        element = OxmlElement(tag)
        parent.append(element)
    for name, value in attributes.items():
        element.set(qn(f"w:{name}"), value)
    return element


def _frame(table, indent_cm, heights):
    tbl_pr = table._tbl.tblPr
    _set(tbl_pr, "w:tblW", w=_twips(FRAME_WIDTH_CM), type="dxa")
    _set(tbl_pr, "w:tblInd", w=_twips(indent_cm), type="dxa")
    _set(tbl_pr, "w:tblLayout", type="fixed")
    borders = _set(tbl_pr, "w:tblBorders")
    for side, style in _FRAME_BORDERS:
        _set(borders, f"w:{side}", val=style, sz=_FRAME_BORDER_SIZE, space="0", color="auto")
    for side in ("insideH", "insideV"):
        _set(borders, f"w:{side}", val="nil")
    table.columns[0].width = Cm(FRAME_WIDTH_CM)
    for row, height, rule in zip(table.rows, heights, ROW_HEIGHT_RULES):
        row.height = Cm(height)
        row.height_rule = rule
        row.cells[0].width = Cm(FRAME_WIDTH_CM)


def _line(cell, text, font_size=COVER_FONT_SIZE, spacing=COVER_LINE_SPACING, **kwargs):
    kwargs.setdefault("alignment", WD_ALIGN_PARAGRAPH.CENTER)
    paragraph = add_paragraph_with_style(cell, text, font_size=font_size, **kwargs)
    paragraph.paragraph_format.line_spacing = spacing
    return paragraph


def _drop_first_paragraph(cell):
    """Порожній абзац, з яким клітинка створюється, - зайвий рядок угорі."""
    first = cell.paragraphs[0]._p
    first.getparent().remove(first)


def _gap(container, points):
    """Порожній абзац рівно на points пунктів заввишки."""
    paragraph = container.add_paragraph()
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(0)
    paragraph.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    paragraph.paragraph_format.line_spacing = Pt(points)
    return paragraph


def _emblem(cell):
    if not os.path.isfile(EMBLEM_FILE_NAME):
        return
    paragraph = _line(cell, "", spacing=1.0)
    paragraph.paragraph_format.space_after = Pt(GAP_BELOW_EMBLEM_PT)
    paragraph.add_run().add_picture(EMBLEM_FILE_NAME, height=Cm(EMBLEM_HEIGHT_CM))


def _approval(cell, lines):
    _gap(cell, GAP_ABOVE_APPROVAL_PT)
    for line in lines:
        if isinstance(line, tuple):
            # Звання й ім'я: ім'я - під правий табулятор. Без виступу, бо
            # виступ - ще й неявний табулятор, на який перескочило б ім'я.
            rank, name = line
            tab = Cm(FRAME_WIDTH_CM - 2 * CELL_MARGIN_CM - APPROVAL_NAME_GAP_CM)
            _line(cell, f"{rank}\t{name}" if name else rank, font_size=APPROVAL_FONT_SIZE, spacing=1.0,
                  alignment=WD_ALIGN_PARAGRAPH.LEFT, left_indent_cm=APPROVAL_INDENT_CM - APPROVAL_HANGING_CM,
                  tab_width=tab)
        else:
            _line(cell, line, font_size=APPROVAL_FONT_SIZE, spacing=1.0, alignment=WD_ALIGN_PARAGRAPH.LEFT,
                  left_indent_cm=APPROVAL_INDENT_CM, first_line_indent_cm=-APPROVAL_HANGING_CM)


def _length_cm(length, default):
    return length.cm if length is not None else default


def add_covers(doc, book):
    """Обкладинка, а за нею, якщо задано, хто затверджує, - титул із
    «ЗАТВЕРДЖУЮ» з нової сторінки. Що далі - з нового розділу
    (docx_utils.start_section), див. book_builder.build_book."""
    _add_cover(doc, book, [], ROW_HEIGHTS_CM, new_page=False)
    approval = approval_lines(book.approver, book.year)
    if approval:
        _add_cover(doc, book, approval, APPROVAL_ROW_HEIGHTS_CM, new_page=True)


def _add_cover(doc, book, approval, heights, new_page):
    unit = book.unit
    section = doc.sections[0]
    text_width_cm = (_length_cm(section.page_width, 21.0) - _length_cm(section.left_margin, 2.5)
                     - _length_cm(section.right_margin, 1.5))
    # tblInd рахується до тексту першої клітинки, тож рамка - на поле клітинки лівіше.
    indent_cm = (text_width_cm - FRAME_WIDTH_CM) / 2 + CELL_MARGIN_CM
    # Відступ рамки від верху аркуша; на другому титулі цей абзац ще й
    # починає нову сторінку.
    top_gap_pt = Cm(FRAME_TOP_CM - _length_cm(section.top_margin, 1.0)).pt
    if top_gap_pt > 0 or new_page:
        _gap(doc, max(top_gap_pt, 1)).paragraph_format.page_break_before = new_page

    table = doc.add_table(rows=len(heights), cols=1)
    _frame(table, indent_cm, heights)
    top, middle, bottom = (row.cells[0] for row in table.rows)
    top.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.TOP
    middle.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    bottom.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.BOTTOM

    _gap(top, GAP_ABOVE_EMBLEM_PT)
    _emblem(top)
    _line(top, MINISTRY)
    if clean_text(unit.get("MILITARY_UNIT", "")):
        _line(top, clean_text(unit["MILITARY_UNIT"]))
    if approval:
        _approval(top, approval)
    _drop_first_paragraph(top)

    for text in title_lines(book.spec, unit, bool(book.regulation)):
        _line(middle, text)
    _drop_first_paragraph(middle)

    settlement = clean_text(unit.get("SETTLEMENT", ""))
    if settlement:
        _line(bottom, settlement)
    _line(bottom, f"{book.year} рік")
    _line(bottom, "", spacing=1.0)
    _drop_first_paragraph(bottom)
