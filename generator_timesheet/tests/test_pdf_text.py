"""PDF з текстовим шаром: текст і таблиці в порядку читання, сторінки-скани."""

from content.pdf_text import is_scan_page, page_has_text, pdf_blocks, scan_pages
from tests.pdf_fixtures import image, make_pdf, table, text

_HEADER = ["№", "Звання", "ПІБ", "Дата"]
_WIDTHS = [30, 80, 200, 80]


def test_blocks_keep_reading_order_of_text_and_tables(tmp_path):
    path = make_pdf(str(tmp_path / "рапорт.pdf"), [[
        text(60, 40, "РАПОРТ про зміни в особовому складі підрозділу станом на ранок"),
        text(60, 70, "1. ПРИБУЛИ до складу сил та засобів:"),
        table(60, 95, _WIDTHS, [_HEADER, ["1", "солдат", "ПЕРШИЙ Перший Перший", "14.12.2026"]]),
        text(60, 150, "2. ВИБУЛИ зі складу сил та засобів:"),
        table(60, 175, _WIDTHS, [_HEADER, ["1", "сержант", "ДРУГИЙ Другий Другий", "13.12.2026"]]),
    ]])

    blocks = pdf_blocks(path)

    assert [kind for kind, _value in blocks] == ["text", "text", "table", "text", "table"]
    assert blocks[1][1].startswith("1. ПРИБУЛИ")
    assert blocks[2][1] == [_HEADER, ["1", "солдат", "ПЕРШИЙ Перший Перший", "14.12.2026"]]
    assert blocks[4][1][1][2] == "ДРУГИЙ Другий Другий"


def test_table_continued_on_next_page_comes_as_second_table(tmp_path):
    path = make_pdf(str(tmp_path / "рапорт.pdf"), [
        [text(60, 40, "РАПОРТ про зміни в особовому складі підрозділу станом на ранок"),
         table(60, 80, _WIDTHS, [_HEADER, ["1", "солдат", "ПЕРШИЙ Перший Перший", "14.12.2026"]])],
        [table(60, 40, _WIDTHS, [["2", "солдат", "ТРЕТІЙ Третій Третій", "14.12.2026"]]),
         text(60, 80, "Командир підрозділу капітан ЧЕТВЕРТИЙ Четвертий Четвертий")],
    ])

    tables = [value for kind, value in pdf_blocks(path) if kind == "table"]

    assert tables[1] == [["2", "солдат", "ТРЕТІЙ Третій Третій", "14.12.2026"]]


def test_page_without_text_is_a_scan(tmp_path):
    path = make_pdf(str(tmp_path / "скан.pdf"), [
        [],
        [text(60, 40, "РАПОРТ про зміни в особовому складі підрозділу станом на ранок дня")],
    ])

    blocks = pdf_blocks(path)

    assert blocks[0] == ("scan", 0)
    assert scan_pages(blocks) == [0]


def test_text_layer_of_question_marks_is_not_usable():
    """PDF зі сканера, де замість кирилиці "?" (реальний випадок, Canon)."""
    assert not page_has_text("Р?П?Р? " * 30 + "??? ????? ??????? " * 20)
    assert not page_has_text("Rapport 14.12.2026")
    assert page_has_text("РАПОРТ про зміни в особовому складі підрозділу станом на ранок")


def test_short_page_without_picture_is_text_and_big_picture_is_a_scan(tmp_path):
    """Продовження таблиці на один рядок - текст; сторінка-фото з текстовим
    шаром сканера - скан (у тексті сканера немає ліній таблиць)."""
    path = make_pdf(str(tmp_path / "рапорт.pdf"), [
        [table(60, 40, _WIDTHS, [["2", "солдат", "ТРЕТІЙ Третій Третій", "14.12.2026"]])],
        [image(0, 0, 595, 842),
         text(60, 40, "РАПОРТ про зміни в особовому складі підрозділу станом на ранок дня")],
        [image(400, 700, 120, 60),
         text(60, 40, "Командир підрозділу капітан ЧЕТВЕРТИЙ Четвертий Четвертий")],
    ])

    blocks = pdf_blocks(path)

    assert scan_pages(blocks) == [1]
    assert blocks[0] == ("table", [["2", "солдат", "ТРЕТІЙ Третій Третій", "14.12.2026"]])
    assert blocks[-1] == ("text", "Командир підрозділу капітан ЧЕТВЕРТИЙ Четвертий Четвертий")
    assert is_scan_page("", 0.0) and is_scan_page("Rapport", 0.0) and not is_scan_page("Рапорт", 0.1)
