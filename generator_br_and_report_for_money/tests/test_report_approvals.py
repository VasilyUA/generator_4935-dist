"""Сторінка погодження рапорту (generators/report_approvals.py)."""
import sys
from pathlib import Path

sys.path.append(str(Path(__file__).resolve().parent.parent))

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Cm, Inches

from formatting.docx_utils import add_paragraph_with_style, set_margins
from generators.report_approvals import APPROVALS_HEADING, NAME_TAB_STOP, add_approvals_page

_APPROVALS = [
    {"position": "Заступник командира військової частини з психологічної підтримки персоналу - начальник відділення "
                 "військової частини А0000", "rank": "підполковник", "name": "Перший ПЕРШИЙ"},
    {"position": "Начальник стройової частини відділення персоналу штабу\nвійськової частини А0000",
     "rank": "лейтенант", "name": "Друга ДРУГА"},
]


def _report_document():
    doc = Document()
    set_margins(doc, Inches(0.7875), Inches(0.7875), Inches(1.18125), Inches(0.3903))
    add_paragraph_with_style(doc, "Командир 0 бат військової частини А0000")
    return doc


def _approval_paragraphs(doc):
    texts = [paragraph.text for paragraph in doc.paragraphs]
    return doc.paragraphs[texts.index(APPROVALS_HEADING):]


def test_no_approvals_adds_nothing():
    doc = _report_document()

    assert add_approvals_page(doc, []) is False
    assert len(doc.sections) == 1


def test_approvals_page_is_a_new_section_with_mirrored_margins():
    """Зворот останнього аркуша: ліве поле - як праве рапорту, праве - як ліве."""
    doc = _report_document()

    assert add_approvals_page(doc, _APPROVALS) is True

    report, approvals = doc.sections
    assert round(approvals.left_margin.cm, 2) == round(report.right_margin.cm, 2)
    assert round(approvals.right_margin.cm, 2) == round(report.left_margin.cm, 2)
    assert approvals.top_margin == report.top_margin and approvals.bottom_margin == report.bottom_margin
    # Без номера сторінки: на першій сторінці секції - власний порожній колонтитул.
    assert approvals.different_first_page_header_footer
    assert not approvals.first_page_header.is_linked_to_previous
    assert all(not paragraph.text for paragraph in approvals.first_page_header.paragraphs)


def test_approvals_page_blocks_follow_the_table_order():
    doc = _report_document()
    add_approvals_page(doc, _APPROVALS)

    texts = [paragraph.text for paragraph in _approval_paragraphs(doc)]

    assert texts == [
        APPROVALS_HEADING,
        "Заступник командира військової частини з психологічної підтримки персоналу - начальник відділення "
        "військової частини А0000",
        "підполковник\tПерший ПЕРШИЙ",
        "",
        "",
        APPROVALS_HEADING,
        "Начальник стройової частини відділення персоналу штабу",
        "військової частини А0000",
        "лейтенант\tДруга ДРУГА",
    ]


def test_approvals_page_layout_of_one_block():
    """Посада - по ширині, звання й ім'я - ліворуч, ім'я з табуляції; шрифт 14."""
    doc = _report_document()
    add_approvals_page(doc, _APPROVALS[:1])

    heading, position, signature = _approval_paragraphs(doc)

    assert heading.alignment == WD_ALIGN_PARAGRAPH.LEFT
    assert position.alignment == WD_ALIGN_PARAGRAPH.JUSTIFY
    assert signature.alignment == WD_ALIGN_PARAGRAPH.LEFT
    assert [round(stop.position.cm, 2) for stop in signature.paragraph_format.tab_stops] == [12.2]
    assert NAME_TAB_STOP == Cm(12.2)
    assert {run.font.size.pt for paragraph in (heading, position, signature) for run in paragraph.runs} == {14}
