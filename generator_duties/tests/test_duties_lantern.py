from datetime import date

from docx import Document
from docx.oxml.ns import qn
from docx.shared import Pt

from duties_fixtures import LANTERN_EXAMPLE
from generators.lantern import LANTERN_FONT_SIZE, add_lantern, lantern_lines

CREATED = date(2027, 1, 1)


def test_lines_follow_settings_without_omitted_ones():
    assert lantern_lines(LANTERN_EXAMPLE, CREATED) == [
        "Надруковано в двох примірниках", "Прим. № 1: 0 бат", "Пункт 1.2 ПСІ ЗСУ-2025",
        "Виконано та надруковано гриф обмеження доступу надав:", "Начальник групи планування 0 бат 00 обр",
        "лейтенант Сьомий СЬОМИЙ", "Виконано на АРМ № 1", "01.01.2027"]
    with_second = lantern_lines({**LANTERN_EXAMPLE, "copy_2": "Прим. № 2: 00 обр, у справу"}, CREATED)
    assert with_second[1:3] == ["Прим. № 1: 0 бат", "Прим. № 2: 00 обр, у справу"]


def test_date_from_settings_replaces_creation_day():
    assert lantern_lines({**LANTERN_EXAMPLE, "date": "02.12.2026"}, CREATED)[-1] == "02.12.2026"


def test_no_lantern_when_nothing_but_date_is_set():
    assert lantern_lines(None, CREATED) == []
    assert lantern_lines({"copies": "", "date": "02.12.2026"}, CREATED) == []


def test_lantern_is_last_page_at_its_bottom():
    doc = Document()
    doc.add_paragraph("кінець книги")
    add_lantern(doc, ["перший рядок", "01.01.2027"])
    section = doc.sections[-1]
    assert len(doc.sections) == 2
    assert section._sectPr.find(qn("w:vAlign")).get(qn("w:val")) == "bottom"
    assert [p.text for p in doc.paragraphs] == ["кінець книги", "перший рядок", "01.01.2027"]
    assert all(run.font.size == Pt(LANTERN_FONT_SIZE) for p in doc.paragraphs[1:] for run in p.runs)
