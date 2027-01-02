import os
import sys

import pytest
from docx import Document
from docx.oxml.ns import qn

from utils import docx_utils
from utils.docx_utils import (
    add_bookmark, add_page_numbers, add_paragraph_with_style, add_toc_entry, align_section_to_bottom,
    enable_update_fields_on_open, save_docx_safely, start_section,
)
from utils.names import signature_name


def test_signature_name():
    assert signature_name("ПЕРШИЙ Перший Перший") == "Перший ПЕРШИЙ"
    assert signature_name("Перший Перший") == "Перший Перший"
    assert signature_name("") == ""


def test_toc_entry_has_dotted_tab_and_pageref_field():
    doc = Document()
    paragraph = add_toc_entry(doc, "1. Розділ", "_RefDuty1")
    instr = paragraph._p.findall(".//" + qn("w:instrText"))
    assert instr[0].text.strip() == "PAGEREF _RefDuty1 \\h"
    tab = paragraph._p.find(".//" + qn("w:tab"))
    assert tab.get(qn("w:leader")) == "dot"


def test_bookmark_wraps_paragraph_text_or_empty_paragraph():
    doc = Document()
    paragraph = add_paragraph_with_style(doc, "Заголовок", bold=["Заго"])
    add_bookmark(paragraph, "_RefDuty1", 1)
    children = [child.tag for child in paragraph._p]
    assert children.index(qn("w:bookmarkStart")) < children.index(qn("w:r"))
    assert children[-1] == qn("w:bookmarkEnd")
    empty = doc.add_paragraph()
    add_bookmark(empty, "_RefDuty2", 2)
    assert empty._p[-1].tag == qn("w:bookmarkEnd")
    assert [r.text for r in paragraph.runs] == ["Заго", "ловок"]


def _section_break(element):
    return element.find(qn("w:pPr") + "/" + qn("w:sectPr"))


def test_section_break_is_kept_in_last_paragraph():
    doc = Document()
    add_paragraph_with_style(doc, "кінець розділу")
    section = start_section(doc)
    add_paragraph_with_style(doc, "новий розділ")
    assert len(doc.sections) == 2 and section._sectPr is doc.sections[-1]._sectPr
    # Без зайвого порожнього абзацу: після заповненої сторінки він дав би порожню.
    assert [p.text for p in doc.paragraphs] == ["кінець розділу", "новий розділ"]
    assert _section_break(doc.paragraphs[0]._p) is not None


def test_section_break_after_table_or_in_empty_document_takes_one_point():
    for with_table in (True, False):
        doc = Document()
        if with_table:
            doc.add_table(rows=1, cols=1)
        start_section(doc)
        holder = doc.paragraphs[0]
        assert _section_break(holder._p) is not None
        assert holder.paragraph_format.line_spacing == docx_utils.Pt(1)
        assert holder.paragraph_format.space_after == docx_utils.Pt(0)


def test_page_number_field_is_inherited_until_next_header():
    doc = Document()
    doc.add_paragraph("текст")
    add_page_numbers(doc.sections[0])
    following = start_section(doc)
    assert following.header.is_linked_to_previous
    instr = following.header._element.findall(".//" + qn("w:instrText"))
    assert [element.text.strip() for element in instr] == ["PAGE"]


def test_section_bottom_alignment_keeps_schema_order():
    doc = Document()
    align_section_to_bottom(doc.sections[0])
    tags = [child.tag for child in doc.sections[0]._sectPr]
    assert tags.index(qn("w:cols")) < tags.index(qn("w:vAlign")) < tags.index(qn("w:docGrid"))


def test_bold_phrases_with_text_after_last_phrase():
    doc = Document()
    paragraph = add_paragraph_with_style(doc, "а Б в", bold=["Б", ""], left_indent_cm=1, tab_width=docx_utils.Cm(5))
    assert [(r.text, r.bold) for r in paragraph.runs] == [("а ", False), ("Б", True), (" в", False)]


def test_enable_update_fields_on_open_is_idempotent():
    doc = Document()
    enable_update_fields_on_open(doc)
    enable_update_fields_on_open(doc)
    assert len(doc.settings.element.findall(qn("w:updateFields"))) == 1


def test_save_docx_safely_retries_then_explains(tmp_path, monkeypatch):
    monkeypatch.setitem(sys.modules, "win32com.client", None)
    calls = []

    class _Doc:
        def save(self, path):
            calls.append(path)
            if len(calls) < 2:
                raise PermissionError("locked")

    save_docx_safely(_Doc(), str(tmp_path / "a.docx"), delay=0)
    assert len(calls) == 2

    class _Locked:
        def save(self, path):
            raise PermissionError("locked")

    with pytest.raises(PermissionError, match="Закрийте"):
        save_docx_safely(_Locked(), str(tmp_path / "a.docx"), attempts=2, delay=0)


def test_close_matching_word_documents(monkeypatch, tmp_path):
    pytest.importorskip("win32com.client")
    import win32com.client
    target = os.path.abspath(tmp_path / "a.docx")
    closed = []

    class _Doc:
        def __init__(self, name):
            self.FullName = name

        def Close(self, SaveChanges):
            closed.append(self.FullName)

    class _Broken:
        @property
        def FullName(self):
            raise RuntimeError("gone")

    class _Word:
        Documents = [_Doc(target), _Doc(str(tmp_path / "b.docx")), _Broken()]

    monkeypatch.setattr(win32com.client, "GetActiveObject", lambda name: _Word())
    docx_utils._close_matching_word_documents(lambda name: name == target)
    assert closed == [target]

    def _raise(name):
        raise RuntimeError("no word")
    monkeypatch.setattr(win32com.client, "GetActiveObject", _raise)
    docx_utils._close_matching_word_documents(lambda name: True)
