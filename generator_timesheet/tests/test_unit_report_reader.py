"""Рапорт підрозділу: зміни з Word, PDF і скану (розпізнані слова - вигадані)."""

from datetime import date

import pytest

import content.bchs_subdivisions as bchs_subdivisions
import content.unit_documents as unit_documents
import content.unit_report_reader as reader
from content.ocr_engine import OcrBox, OcrPage, fold
from content.unit_documents import SCAN_METHOD, DocumentContent, make_person
from tests.docx_fixtures import ARRIVAL_HEADER, DEPARTURE_HEADER, write_daily_report
from tests.pdf_fixtures import make_pdf, table, text

UNITS = ("Альфа", "Браво")
FIRST = "ПЕРШИЙ Перший Перший"
SECOND = "ДРУГИЙ Другий Другий"
COMMANDER = "КОМАНДИРОВ Командир Командирович"


@pytest.fixture(autouse=True)
def fake_units(monkeypatch):
    monkeypatch.setattr(unit_documents, "file_subdivision",
                        lambda name, subdivisions=UNITS: bchs_subdivisions.file_subdivision(name, UNITS))


def _people():
    return [make_person(FIRST, "Альфа", "солдат", "ОБЛІК"), make_person(SECOND, "Альфа", "сержант", "ОБЛІК"),
            make_person(COMMANDER, "Альфа", "капітан", "ОБЛІК")]


def test_word_report_gives_changes_with_section_date_and_place(tmp_path):
    path = write_daily_report(tmp_path / "Альфа рапорт 15.12.2026.docx", groups=[
        ("1. ПРИБУЛИ до складу сил та засобів:", [(None, ARRIVAL_HEADER, [
            ["1", "солдат", FIRST, "стрілець", "14.12.2026", "з щорічної відпустки"]])]),
        ("2. ВИБУЛИ зі складу сил та засобів:", [("У відпустку:", DEPARTURE_HEADER, [
            ["1", "сержант", SECOND, "водій", "15.12.2026", "щорічна відпустка"]])]),
    ])

    report = reader.read_unit_report(path, _people())

    assert report.unit == "Альфа" and report.unit_source == reader.UNIT_FROM_FILE_NAME
    assert report.is_read and not report.no_changes
    first, second = report.changes
    assert (first.pib, first.date, first.rank, first.place) == (FIRST, date(2026, 12, 14), "солдат",
                                                                 "з щорічної відпустки")
    assert first.section.startswith("1. ПРИБУЛИ") and not first.from_ocr
    assert (second.pib, second.date, second.heading) == (SECOND, date(2026, 12, 15), "У відпустку:")


def test_report_without_changes_is_read(tmp_path):
    path = tmp_path / "рапорт Браво.docx"
    from docx import Document
    document = Document()
    for line in ("РАПОРТ", "Доповідаю, що станом на 16 годину 14 грудня 2026 року за поточну добу",
                 "змін не відбулося.", "Командир взводу"):
        document.add_paragraph(line)
    document.save(str(path))

    report = reader.read_unit_report(str(path), _people())

    assert report.is_read and report.no_changes and report.changes == []
    assert report.unit == "Браво"


def test_pdf_table_continued_on_next_page_keeps_columns(tmp_path):
    header = ["№", "Звання", "Прізвище ім'я по батькові", "Дата вибуття"]
    widths = [30, 80, 200, 80]
    path = make_pdf(str(tmp_path / "рапорт Альфа.pdf"), [
        [text(60, 40, "РАПОРТ про зміни в особовому складі підрозділу станом на ранок"),
         text(60, 70, "2. ВИБУЛИ зі складу сил та засобів:"),
         table(60, 95, widths, [header, ["1", "солдат", FIRST, "14.12.2026"]])],
        [table(60, 40, widths, [["2", "сержант", SECOND, "15.12.2026"]])],
    ])

    report = reader.read_unit_report(path, _people())

    assert [(change.pib, change.date) for change in report.changes] == [
        (FIRST, date(2026, 12, 14)), (SECOND, date(2026, 12, 15))]


def _box(value, x, y, height=40, score=0.95):
    width = 22 * len(value)
    return OcrBox(value, x, y, x + width, y + height, score)


def _line(*boxes):
    return OcrBox(" ".join(box.text for box in boxes), boxes[0].x0, min(b.y0 for b in boxes),
                  boxes[-1].x1, max(b.y1 for b in boxes), 0.95)


def _scan_page():
    heading = [_box("1.", 100, 300), _box("ВИБУЛИ", 150, 300), _box("зі", 330, 300), _box("складу", 400, 300)]
    # Описки, як у справжньому OCR: й->и, і->и.
    row = [_box("1", 100, 500), _box("солдат", 160, 500), _box("ПЕРШИИ", 400, 500), _box("Перший", 560, 500),
           _box("Перший", 720, 500), _box("14.12.2026", 900, 500), _box("відпустка", 1150, 500)]
    unknown_row = [_box("2", 100, 600), _box("солдат", 160, 600), _box("НЕВІДОМИЙ", 400, 600),
                   _box("Новий", 640, 600), _box("Новенький", 780, 600), _box("15.12.2026", 1000, 600)]
    signature = [_box("Командир", 100, 900), _box("капітан", 100, 960), _box("КОМАНДИРОВ", 600, 960),
                 _box("Командир", 860, 960), _box("Командирович", 1080, 960)]
    lines = [_line(*heading), _line(*row), _line(*unknown_row), _line(*signature[:1]), _line(*signature[1:])]
    words = heading + row + unknown_row + signature
    return OcrPage(2480, 3508, lines, words)


def test_scan_rows_need_a_known_person_and_a_date_in_the_same_row(tmp_path, monkeypatch):
    path = tmp_path / "фото.jpg"
    path.write_bytes(b"")
    monkeypatch.setattr(reader, "read_document",
                        lambda _path, cache_dir=None: DocumentContent(SCAN_METHOD, [], [(0, _scan_page())]))

    report = reader.read_unit_report(str(path), _people())

    [change] = report.changes
    assert (change.pib, change.date, change.from_ocr) == (FIRST, date(2026, 12, 14), True)
    assert "ВИБУЛИ" in change.section and change.place == "відпустка"
    # Підпис командира - без дати в рядку, тож не зміна; невідома людина з
    # датою - на ручну перевірку.
    assert len(report.manual_rows) == 1 and "НЕВІДОМИЙ" in report.manual_rows[0]
    # Підрозділу в назві немає - за людьми з рапорту.
    assert report.unit == "Альфа" and report.unit_source == reader.UNIT_FROM_PEOPLE
    assert report.mentions(COMMANDER) and not report.mentions("ТРЕТІЙ Третій Третій")


def test_one_person_per_scanned_row(tmp_path, monkeypatch):
    """Рядок таблиці - одна людина: слова місця, схожі на ПІБ іншої людини,
    не дають їй зміни з датою цього рядка (реальний випадок 17.12.2026)."""
    heading = [_box("1.", 100, 300), _box("ПРИБУЛИ", 150, 300)]
    row = [_box("1", 100, 500), _box("солдат", 160, 500), _box("ПЕРШИИ", 400, 500), _box("Перший", 560, 500),
           _box("Перший", 720, 500), _box("14.12.2026", 900, 500), _box("від", 1150, 500),
           _box("ДРУГИИ", 1250, 500), _box("Другий", 1400, 500)]
    page = OcrPage(2480, 3508, [_line(*heading), _line(*row)], heading + row)
    path = tmp_path / "фото.jpg"
    path.write_bytes(b"")
    monkeypatch.setattr(reader, "read_document",
                        lambda _path, cache_dir=None: DocumentContent(SCAN_METHOD, [], [(0, page)]))

    report = reader.read_unit_report(str(path), _people())

    assert [change.pib for change in report.changes] == [FIRST]


FREEFORM_TEXT = (f"солдат {FIRST} під час лікування 15.12.2026 закінчив проходження ВЛК, 17.12.2026 вибув у "
                 "відпустку для лікування після поранення на 30 календарних днів, згідно висновку ВЛК від "
                 "16.12.2026 № 1.")


def test_word_report_of_freeform_section_only(tmp_path):
    """Реальний випадок 18.12.2026: рапорт підрозділу лише з розділом "Поза
    межами ..." (вільний текст, без ПРИБУЛИ/ВИБУЛИ) був "не перевірено".
    Зміна - людина, дата дії (не дата ВЛК чи висновку) і що сталося; "без
    змін" і підпис ("ТВО командира") - не зміни й не ручна перевірка."""
    path = write_daily_report(tmp_path / "Альфа рапорт 18.12.2026.docx", freeform_paragraphs=[
        FREEFORM_TEXT, "Без будь-яких змін."], signature=("ТВО командира взводу", f"лейтенант {COMMANDER}"))

    report = reader.read_unit_report(path, _people())

    assert report.is_read and report.manual_rows == []
    [change] = report.changes
    assert (change.pib, change.date, change.extra_dates) == (FIRST, date(2026, 12, 17),
                                                             (date(2026, 12, 15), date(2026, 12, 16)))
    assert change.place == "вибув у відпустку для лікування після поранення на 30 календарних днів"
    assert change.section.startswith("Поза межами") and not change.from_ocr


def _freeform_page(indent=True):
    """Скан розділу "Поза межами ...": абзац - рядок з відступом і
    продовження від лівого поля (indent=False - усі рядки з одного поля)."""
    first_x, rest_x = (300, 200) if indent else (200, 200)
    heading = [_box("1.", 240, 300), _box("Поза", 290, 300), _box("межами", 400, 300), _box("складу:", 560, 300)]
    para = [_box("солдат", first_x, 400), _box("ПЕРШИИ", first_x + 160, 400), _box("Перший", first_x + 320, 400),
            _box("Перший", first_x + 480, 400), _box("15.12.2026", first_x + 640, 400),
            _box("закинчив", first_x + 900, 400), _box("ВЛК,", first_x + 1100, 400)]
    para_next = [_box("17.12.2026", rest_x, 460), _box("вибув", rest_x + 240, 460), _box("у", rest_x + 380, 460),
                 _box("видпустку.", rest_x + 420, 460)]
    unknown = [_box("солдат", first_x, 560), _box("НЕВІДОМИЙ", first_x + 160, 560), _box("Новий", first_x + 400, 560),
               _box("Новенький", first_x + 540, 560), _box("16.12.2026", first_x + 780, 560),
               _box("госпиталізований.", first_x + 1020, 560)]
    signature = [_box("ТВО", 200, 800), _box("командира", 290, 800), _box("лейтенант", 200, 860),
                 _box("КОМАНДИРОВ", 420, 860), _box("Командир", 680, 860), _box("Командирович", 880, 860),
                 _box("18.12.2026", 1300, 860)]
    lines = [_line(*heading), _line(*para), _line(*para_next), _line(*unknown), _line(*signature[:2]),
             _line(*signature[2:])]
    return OcrPage(2480, 3508, lines, heading + para + para_next + unknown + signature)


@pytest.mark.parametrize("indent", [True, False])
def test_scanned_freeform_section_by_paragraphs(tmp_path, monkeypatch, indent):
    path = tmp_path / "фото.jpg"
    path.write_bytes(b"")
    monkeypatch.setattr(reader, "read_document", lambda _path, cache_dir=None: DocumentContent(
        SCAN_METHOD, [], [(0, _freeform_page(indent))]))

    report = reader.read_unit_report(str(path), _people())

    assert report.is_read
    [change] = report.changes
    assert (change.pib, change.date, change.extra_dates, change.from_ocr) == (
        FIRST, date(2026, 12, 17), (date(2026, 12, 15),), True)
    assert change.place == "вибув у видпустку" and change.section.startswith("1. Поза межами")
    # Абзац невідомої людини з датою - на ручну перевірку; підпис з датою - ні.
    assert len(report.manual_rows) == 1 and "НЕВІДОМИЙ" in report.manual_rows[0]


def test_unreadable_scan_is_not_read(tmp_path, monkeypatch):
    path = tmp_path / "фото.jpg"
    path.write_bytes(b"")
    monkeypatch.setattr(reader, "read_document",
                        lambda _path, cache_dir=None: DocumentContent("", reason="розпізнавання недоступне: тест"))

    report = reader.read_unit_report(str(path), _people())

    assert not report.is_read and report.reason == "розпізнавання недоступне: тест"


def test_parse_date_accepts_short_years_and_rejects_impossible_dates():
    assert reader.parse_date("з 14.12.26 по 28.12.26") == (date(2026, 12, 14), "14.12.26")
    assert reader.parse_date("31.02.2026 і 01.03.2026") == (date(2026, 3, 1), "01.03.2026")
    assert reader.parse_date("без дати") is None


def test_document_kind_by_name_and_text():
    assert unit_documents.kind_by_name("РОП-ВОП Альфа.xlsx") == unit_documents.SCHEDULE_KIND
    assert unit_documents.kind_by_name("рапорт Альфа.pdf") == unit_documents.REPORT_KIND
    assert unit_documents.kind_by_name("13.12.26.pdf") is None
    assert unit_documents.kind_by_text("РАПОПТ\nДоповідаю ...") == unit_documents.REPORT_KIND
    assert unit_documents.kind_by_text("Доповідаю, що за добу руху особового складу\nвзводу не відбулося.") == \
        unit_documents.REPORT_KIND
    # Реальні рапорти пишуть і "не відбувалось".
    for text in ("за попередню добу руху особового складу не відбувалось.", "за попередню добу змін не відбувалось."):
        assert unit_documents.NO_CHANGES_RE.search(fold(text))
    assert not unit_documents.NO_CHANGES_RE.search(fold("Зміни: прибули 2 особи, вибула 1 особа."))
    assert unit_documents.kind_by_text("ВІДПУСКНИЙ КВИТОК\nВибув ... Прибув ...") == unit_documents.OTHER_KIND
    grid = "ВІДОМІСТЬ " + " ".join(f"{day:02d}" for day in range(1, 32)) + " роп воп воп"
    assert unit_documents.kind_by_text(grid) == unit_documents.SCHEDULE_KIND
