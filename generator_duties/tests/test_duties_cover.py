from docx.enum.table import WD_ROW_HEIGHT_RULE
from docx.oxml.ns import qn
from docx.shared import Cm

from constants import BOOKS, SHEET_FUNCTIONAL
from content.docx_text import ParagraphSpec
from content.duties_table import DutiesTable, SheetDuties
from duties_fixtures import make_positions
from generators import cover
from generators.book_builder import BookInput, Signer, build_book
from generators.cover import (
    APPROVAL_HANGING_CM, APPROVAL_INDENT_CM, APPROVAL_ROW_HEIGHTS_CM, APPROVE_WORD, CELL_MARGIN_CM, FRAME_TOP_CM,
    FRAME_WIDTH_CM, MINISTRY, ROW_HEIGHT_RULES, ROW_HEIGHTS_CM, approval_lines, battalion_nominative, title_lines,
)

UNIT = {"MILITARY_UNIT": "Військова частина А0000", "MILITARY_UNIT_GENITIVE": "військової частини А0000",
        "BATTALION_GENITIVE": "1 батальйону X", "SETTLEMENT": "н.п. Н.П.1"}
APPROVER = {"position": "Командир військової частини А0000", "rank": "полковник", "name": "Перший ПЕРШИЙ",
            "date": ""}


REGULATION = (ParagraphSpec("ПОЛОЖЕННЯ", True, True), ParagraphSpec("1. Призначення."))


def _cover(approver=None, unit=UNIT, regulation=REGULATION):
    book = BookInput(BOOKS[0], 2027, unit, Signer(), make_positions(), SheetDuties(DutiesTable(), SHEET_FUNCTIONAL),
                     regulation=list(regulation), approver=approver or {})
    doc, _ = build_book(book)
    return doc, doc.tables[0]


def _covers(doc):
    """Рамки титулів - усі таблиці, крім останньої (лист ознайомлення)."""
    return doc.tables[:-1]


def _cell_texts(table, row):
    return [paragraph.text for paragraph in table.rows[row].cells[0].paragraphs]


def test_battalion_nominative():
    assert battalion_nominative("1 батальйону X") == "1 батальйон X"
    assert battalion_nominative("батальйону") == "батальйон"


def test_title_lines_with_and_without_regulation():
    assert title_lines(BOOKS[0], UNIT, True) == [
        "Положення про 1 батальйон X", "та функціональні обов’язки особового складу", "1 батальйону X",
        "військової частини А0000"]
    assert title_lines(BOOKS[1], UNIT, False) == [
        "Посадові обов’язки особового складу", "1 батальйону X", "військової частини А0000"]
    assert title_lines(BOOKS[0], {}, True) == ["Функціональні обов’язки особового складу"]


def test_approval_lines():
    assert approval_lines({}, 2027) == []
    assert approval_lines({"date": "__.01.2027"}, 2027) == []
    assert approval_lines(APPROVER, 2027) == [
        APPROVE_WORD, "Командир військової частини А0000", ("полковник", "Перший ПЕРШИЙ"), "__.__.202_"]
    assert approval_lines({**APPROVER, "date": "__.01.2027"}, 2027)[-1] == "__.01.2027"


def test_cover_is_double_frame_of_three_rows():
    doc, table = _cover()
    borders = table._tbl.tblPr.find(qn("w:tblBorders"))
    style = {side: borders.find(qn(f"w:{side}")).get(qn("w:val"))
             for side in ("top", "left", "bottom", "right", "insideH")}
    assert style == {"top": "thinThickSmallGap", "left": "thinThickSmallGap", "bottom": "thickThinSmallGap",
                     "right": "thickThinSmallGap", "insideH": "nil"}
    assert len(table.rows) == len(ROW_HEIGHTS_CM) and len(table.columns) == 1
    assert [row.height_rule for row in table.rows] == list(ROW_HEIGHT_RULES)
    assert ROW_HEIGHT_RULES[1:] == (WD_ROW_HEIGHT_RULE.EXACTLY,) * 2  # назва й рік - на своїх місцях
    assert [round(row.height.cm, 2) for row in table.rows] == list(ROW_HEIGHTS_CM)
    assert abs(table.columns[0].width - Cm(FRAME_WIDTH_CM)) < Cm(0.01)
    # Як у зразку: посередині поля тексту (не сторінки), верх - FRAME_TOP_CM від краю аркуша.
    section = doc.sections[0]
    page_width, left, right, top = section.page_width, section.left_margin, section.right_margin, section.top_margin
    assert page_width is not None and left is not None and right is not None and top is not None
    indent = int(table._tbl.tblPr.find(qn("w:tblInd")).get(qn("w:w")))
    centered = (page_width - left - right - Cm(FRAME_WIDTH_CM)) / 2 + Cm(CELL_MARGIN_CM)
    assert abs(Cm(indent / 567) - centered) < Cm(0.01)
    # Перед рамкою - лише абзац-відступ від верху, за нею - розрив розділу і ЗМІСТ.
    body = list(doc.element.body)
    position = body.index(table._tbl)
    gap, section_break, following = body[position - 1], body[position + 1], body[position + 2]
    assert position == 1 and gap.tag == qn("w:p")
    spacing = gap.find(".//" + qn("w:spacing"))
    assert abs(Cm(int(spacing.get(qn("w:line"))) / 567) - (Cm(FRAME_TOP_CM) - top)) < Cm(0.01)
    # Розрив розділу - в абзаці в 1 пт (уміщується під рамкою): порожньої сторінки за титулом немає.
    assert section_break.find(qn("w:pPr") + "/" + qn("w:sectPr")) is not None
    spacing = section_break.find(".//" + qn("w:spacing"))
    assert (spacing.get(qn("w:line")), spacing.get(qn("w:lineRule")), spacing.get(qn("w:after"))) == ("20", "exact", "0")
    assert following.tag == qn("w:p") and "ЗМІСТ" in "".join(following.itertext())


def test_cover_texts_emblem_and_bottom_lines():
    _, table = _cover()
    top = _cell_texts(table, 0)
    assert top == ["", "", MINISTRY, "Військова частина А0000"]
    assert table.rows[0].cells[0]._tc.find(".//" + qn("w:drawing")) is not None
    assert _cell_texts(table, 1) == title_lines(BOOKS[0], UNIT, True)
    assert _cell_texts(table, 2) == ["н.п. Н.П.1", "2027 рік", ""]
    without_settlement = {**UNIT, "SETTLEMENT": ""}
    _, table = _cover(unit=without_settlement, regulation=())
    assert _cell_texts(table, 2) == ["2027 рік", ""]
    assert _cell_texts(table, 1) == title_lines(BOOKS[0], without_settlement, False)


def test_only_cover_without_approver():
    doc, table = _cover()
    assert len(_covers(doc)) == 1
    assert APPROVE_WORD not in _cell_texts(table, 0)


def test_second_cover_with_approval_starts_new_page():
    doc, first = _cover(APPROVER)
    covers = _covers(doc)
    assert len(covers) == 2
    table = covers[1]
    # Обкладинка - без «ЗАТВЕРДЖУЮ»; назва, населений пункт і рік - ті самі на обох.
    assert _cell_texts(first, 0) == ["", "", MINISTRY, "Військова частина А0000"]
    assert [_cell_texts(first, row) for row in (1, 2)] == [_cell_texts(table, row) for row in (1, 2)]
    assert [round(row.height.cm, 2) for row in table.rows] == list(APPROVAL_ROW_HEIGHTS_CM)
    assert round(sum(APPROVAL_ROW_HEIGHTS_CM), 2) == round(sum(ROW_HEIGHTS_CM), 2)  # рамки однакові
    body = list(doc.element.body)
    position = body.index(table._tbl)
    assert position == body.index(first._tbl) + 2
    assert body[position - 1].find(".//" + qn("w:pageBreakBefore")) is not None
    top = _cell_texts(table, 0)
    assert top[top.index(APPROVE_WORD):] == [
        APPROVE_WORD, "Командир військової частини А0000", "полковник\tПерший ПЕРШИЙ", "__.__.202_"]
    paragraphs = table.rows[0].cells[0].paragraphs
    rank_line = paragraphs[top.index("полковник\tПерший ПЕРШИЙ")].paragraph_format
    assert len(rank_line.tab_stops) == 1 and not rank_line.first_line_indent
    position_line = paragraphs[top.index("Командир військової частини А0000")].paragraph_format
    assert abs(position_line.left_indent - Cm(APPROVAL_INDENT_CM)) < Cm(0.01)
    assert abs(position_line.first_line_indent + Cm(APPROVAL_HANGING_CM)) < Cm(0.01)
    assert abs(rank_line.left_indent - (position_line.left_indent + position_line.first_line_indent)) < Cm(0.01)


def test_cover_without_emblem_file(monkeypatch, tmp_path):
    monkeypatch.setattr(cover, "EMBLEM_FILE_NAME", str(tmp_path / "немає.png"))
    _, table = _cover()
    assert table.rows[0].cells[0]._tc.find(".//" + qn("w:drawing")) is None
    assert MINISTRY in _cell_texts(table, 0)
