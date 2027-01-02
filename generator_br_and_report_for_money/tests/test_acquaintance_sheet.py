"""Аркуш доведення - на одній сторінці й у межах полів, заголовок і ліхтарик -
12 кеглем (formatting/acquaintance_sheet.py, formatting/text_metrics.py).
Імена вигадані."""
import pytest
from docx import Document
from docx.shared import Cm
from docx.text.paragraph import Paragraph

import formatting.acquaintance_sheet as sheet_module
from formatting.acquaintance_sheet import add_acquaintance_sheet
from formatting.docx_utils import set_margins
from formatting.text_metrics import Text, line_height_cm, text_width_cm
from utils import project_settings as ps

LANTERN = dict(ps.DEFAULT_LANTERN_TEXTS, LANTERN_PERSON="лейтенант Шостий ШОСТИЙ")
LONG_POSITION = "Заступник командира батальйону з морально-психологічного забезпечення - начальник відділення"


def _people(count, position=LONG_POSITION):
    return [{"short": f"П{index}", "position": f"{position} {index}", "rank": "старший лейтенант",
             "pib": f"ПЕРШИЙ{index} Перший Першович", "tvo": None} for index in range(count)]


def _sheet(people, empty_rows=5):
    doc = Document()
    set_margins(doc, Cm(2), Cm(2), Cm(3), Cm(1))  # як у БР
    doc.add_paragraph("Текст бойового розпорядження")
    texts = dict(ps.DEFAULT_ACQUAINTANCE_TEXTS, AQ_EMPTY_ROWS=str(empty_rows))
    add_acquaintance_sheet(doc, "01.12.2026", number="5", higher_commanders=[person["short"] for person in people],
                           subdivisions=[], texts=texts, lantern=LANTERN, people=people)
    return doc


def _table_size(doc):
    sizes = {run.font.size.pt for row in doc.tables[-1].rows for cell in row.cells
             for paragraph in cell.paragraphs for run in paragraph.runs}
    assert len(sizes) == 1
    return sizes.pop()


def _text_width_cm(doc):
    section = doc.sections[-1]
    return (section.page_width - section.left_margin - section.right_margin) / 360000


def _widths_cm(doc):
    return [cell.width / 360000 for cell in doc.tables[-1].rows[0].cells]


def test_few_people_keep_12pt_and_one_blank_line_before_lantern():
    doc = _sheet(_people(3, position="Командир підрозділу"))

    assert _table_size(doc) == 12
    assert sum(_widths_cm(doc)) <= _text_width_cm(doc)
    title = next(paragraph for paragraph in doc.paragraphs if paragraph.text == "АРКУШ ДОВЕДЕННЯ")
    assert title.paragraph_format.page_break_before
    blank = Paragraph(doc.tables[-1]._tbl.getnext(), doc._body)
    assert blank.text == ""
    assert Paragraph(blank._p.getnext(), doc._body).text == "Надруковано в двох примірниках"
    lantern = doc.paragraphs[-9:]
    assert [paragraph.text for paragraph in lantern][-2:] == ["Виконано на АРМ № ___", "01.12.2026"]
    for paragraph in [title, *lantern]:
        assert {run.font.size.pt for run in paragraph.runs} == {12}


def test_many_people_get_smaller_table_font_to_stay_on_one_page():
    doc = _sheet(_people(22))

    assert 8 <= _table_size(doc) < 12
    assert sum(_widths_cm(doc)) <= _text_width_cm(doc)
    assert all(width > 1 for width in _widths_cm(doc))


def test_sheet_that_cannot_fit_warns_once_in_yellow(capsys):
    people = _people(60)

    with sheet_module.officials_for_run(None):
        first, second = _sheet(people), _sheet(people)

    assert _table_size(first) == _table_size(second) == 8
    assert capsys.readouterr().out.count("не вміщуються на одну сторінку") == 1


def test_long_word_never_spills_out_of_its_column():
    people = _people(2, position="Начальник штабу-заступник командира батальйону")
    texts = [[Text(cell) for cell in row] for row in [
        ["Посада", "Військове звання", "Підпис", "П.І.Б", "Дата ознайомлення"],
        *[[person["position"], person["rank"], "", person["pib"], "01.12.2026"] for person in people]]]

    widths, _height = sheet_module._column_widths(texts, 12, 17.0)

    assert sum(widths) == pytest.approx(17.0)
    for column, width in enumerate(widths):
        assert all(row[column].longest_piece_cm(12) <= width - sheet_module._CELL_PADDING_CM + 1e-9 for row in texts)


def test_text_metrics_wrap_like_word():
    name = Text("ПЕРШИЙ Перший Першович")

    assert name.lines(100, 12) == 1
    assert name.lines(name.longest_piece_cm(12) + 0.01, 12) == 3
    # Перенос після дефіса: "штабу-" і "заступник" - окремі шматки.
    assert Text("штабу-заступник").longest_piece_cm(12) == pytest.approx(text_width_cm("заступник", 12))
    assert Text("Ш" * 20).lines(1.0, 12) >= 8  # задовге слово - по літерах
    assert text_width_cm("аркуш", 24) == pytest.approx(2 * text_width_cm("аркуш", 12))
    assert line_height_cm(12) == pytest.approx(12 * 1.15 * 2.54 / 72)
