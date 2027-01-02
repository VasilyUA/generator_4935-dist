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


@pytest.mark.parametrize("line, expected", [
    ("1. ПРИБУЛИ до складу сил та засобів:", reader.ARRIVED),
    ("2. ВИБУЛИ зі складу сил та засобів:", reader.LEFT),
    # Реальні рапорти: 24.12, 19.12 (скани, з описками OCR) і 10.12.2026.
    ("1. ПРИбУТТЯ в склад сил та засобів:", reader.ARRIVED),
    ("1. ВибУТТЯ з складу сил та засобів:", reader.LEFT),
    ("2. ВИБУВ з пункту постійної дислокації:", reader.LEFT),
    ("ПРИБУТТЯ:", reader.ARRIVED), ("II. Вибуття зі складу", reader.LEFT), ("1. УБУТТЯ", reader.LEFT),
    ("Тут вказуєте в/сл звідки вони прибули та коли вони прибули.", reader.ARRIVED),  # підказка шаблону
    # Шапка таблиці, клітинка місця, вільний текст.
    ("Дата прибуття", None), ("вибуття", None), ("Куди прибув", None), ("Звідки прибули", None),
    ("№ Звання Посада Дата прибуття", None), ("вибуття відпустки, куди вибув", None),
    ("Прибув до пункту постійної дислокації", None), ("вибуття з пункту постійної дислокації у відпустку", None),
    ("військової частини, за поточну добу відбулися зміни, а саме:", None), ("", None),
])
def test_section_heading_in_any_form(line, expected):
    assert reader.section_direction(line) == expected


TWO_DATES_HEADER = ["№", "Звання", "Прізвище ім'я \nпо батькові", "Посада", "Дата вибуття", "Дата прибуття"]


def test_word_report_with_two_dates_takes_the_date_of_the_section(tmp_path):
    """Таблиця з "Дата вибуття" і "Дата прибуття": дата зміни - та, що
    відповідає розділу. Порожня вона - зміна без дати; розділу не впізнано -
    можливі обидві дати."""
    row = lambda pib, left, arrived: ["1", "солдат", pib, "стрілець", left, arrived]  # noqa: E731
    path = write_daily_report(tmp_path / "Альфа рапорт 24.12.2026.docx", groups=[
        ("Зміни:", [(None, TWO_DATES_HEADER, [row(COMMANDER, "20.12.2026", "24.12.2026")])]),
        ("1. ПРИБУТТЯ в склад сил та засобів:", [(None, TWO_DATES_HEADER, [
            row(FIRST, "24.11.2026", "24.12.2026"), row(SECOND, "24.11.2026", "")])]),
        ("2. ВИБУТТЯ з складу сил та засобів:", [(None, TWO_DATES_HEADER, [row(FIRST, "24.12.2026", "07.01.2027")])]),
    ])

    report = reader.read_unit_report(path, _people())

    assert report.is_read and report.sections_found
    assert [(change.pib, change.direction, change.date, change.extra_dates) for change in report.changes] == [
        (COMMANDER, "", date(2026, 12, 20), (date(2026, 12, 24),)),
        (FIRST, reader.ARRIVED, date(2026, 12, 24), ()),
        (SECOND, reader.ARRIVED, None, ()),
        (FIRST, reader.LEFT, date(2026, 12, 24), ()),
    ]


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


def _read_scan(tmp_path, monkeypatch, lines):
    """Рапорт зі сторінки-скану, де lines - рядки [слова (OcrBox)]."""
    page = OcrPage(2480, 3508, [_line(*line) for line in lines], [word for line in lines for word in line])
    path = tmp_path / "фото.jpg"
    path.write_bytes(b"")
    monkeypatch.setattr(reader, "read_document",
                        lambda _path, cache_dir=None: DocumentContent(SCAN_METHOD, [], [(0, page)]))
    return reader.read_unit_report(str(path), _people())


def _two_dates_scan(heading, header=True, arrived="24.12.2026"):
    """Реальний скан 24.12.2026 (люди вигадані): ПІБ у три рядки, дві колонки
    дат, "Дата" і "вибуття" в шапці - окремими рядками, обидві дати - на
    одній висоті."""
    x, lines = 100, [[]]
    for word in heading.split():
        lines[0].append(_box(word, x, 300))
        x = lines[0][-1].x1 + 20
    if header:
        lines += [[_box("Прізвище", 500, 390)], [_box("Дата", 1000, 390)],
                  [_box("Дата", 1300, 415), _box("прибуття", 1400, 415)],
                  [_box("по", 500, 440), _box("батькови", 560, 440)], [_box("вибуття", 970, 440)]]
    return lines + [
        [_box("ПЕРШИИ", 500, 510)], [_box("1", 100, 560)], [_box("солдат", 200, 560)], [_box("Перший", 500, 560)],
        [_box("24.11.2026", 950, 560)], [_box(arrived, 1350, 560)], [_box("Перший", 500, 610)],
        [_box("капітан", 100, 900)], [_box("Командир", 900, 900), _box("КОМАНДИРОВ", 1100, 900)]]


@pytest.mark.parametrize("heading, direction, day", [
    ("1. ПРИбУТТЯ в склад сил та засобів:", reader.ARRIVED, date(2026, 12, 24)),
    ("1. ВИБУТТЯ з складу сил та засобів:", reader.LEFT, date(2026, 11, 24)),
    ("1. ПРИБУЛИ до складу сил та засобів:", reader.ARRIVED, date(2026, 12, 24)),
])
def test_scan_with_two_dates_takes_the_date_of_the_section(tmp_path, monkeypatch, heading, direction, day):
    """Реальний рапорт 24.12.2026: "ПРИБУТТЯ в склад сил ..." і прибулий у
    таблиці - а програма писала "на скані не знайдено розділів
    ПРИБУЛИ/ВИБУЛИ". Дата - з колонки свого розділу: з чужою датою зміна
    мовчки не звірялась би. Друга дата - не місце й не ручна перевірка."""
    report = _read_scan(tmp_path, monkeypatch, _two_dates_scan(heading))

    assert report.is_read and report.reason == "" and report.manual_rows == []
    [change] = report.changes
    assert (change.pib, change.direction, change.date, change.extra_dates) == (FIRST, direction, day, ())
    assert change.place == ""


def test_scan_with_two_dates_never_guesses_the_wrong_one(tmp_path, monkeypatch):
    """Шапки не прочитано - можливі обидві дати; дату прибуття не прочитано -
    зміна без дати, а не з датою вибуття (з нею людину не звірили б)."""
    heading = "1. ПРИБУТТЯ в склад сил:"
    [change] = _read_scan(tmp_path, monkeypatch, _two_dates_scan(heading, header=False)).changes
    assert {change.date, *change.extra_dates} == {date(2026, 11, 24), date(2026, 12, 24)}

    [change] = _read_scan(tmp_path, monkeypatch, _two_dates_scan(heading, arrived="24.1Z.202б")).changes
    assert (change.date, change.extra_dates, change.direction, change.place) == (None, (), reader.ARRIVED, "24.1Z.202б")


def test_scan_row_above_the_first_read_section_is_not_lost(tmp_path, monkeypatch):
    """Реальний скан 11.12.2026: заголовок першого розділу розпізнавання
    пропустило, другий прочитало - і людина з першої таблиці мовчки зникала.
    Напрямок - за колонкою дати; дата зі вступу рапорту - не рядок таблиці."""
    report = _read_scan(tmp_path, monkeypatch, [
        [_box("станом", 100, 200), _box("на", 260, 200), _box("14.12.2026", 320, 200)],
        [_box("Прізвище", 400, 400)], [_box("Дата", 900, 380)], [_box("ирибугтя", 900, 425)],
        [_box("1", 100, 520), _box("ПЕРШИИ", 400, 520), _box("Перший", 560, 520), _box("Перший", 720, 520),
         _box("15.12.2026", 900, 520)],
        [_box("2", 100, 640), _box("НЕВІДОМИЙ", 400, 640), _box("Новий", 640, 640), _box("15.12.2026", 900, 640)],
        [_box("2.", 100, 900), _box("ВИБУЛИ", 160, 900), _box("зі", 320, 900), _box("складу", 380, 900)],
    ])

    [change] = report.changes
    assert (change.pib, change.direction, change.date) == (FIRST, reader.ARRIVED, date(2026, 12, 15))
    assert report.manual_rows == ["2 НЕВІДОМИЙ Новий 15.12.2026"]


def test_scanned_place_is_read_line_by_line_without_the_header(tmp_path, monkeypatch):
    """Клітинка місця - рядок за рядком, без шапки й сусіднього рядка таблиці
    (на реальному скані 19.12.2026 було "Прибув завдань Куди в район з ...")."""
    row = lambda y, *name: [  # noqa: E731
        [_box(word, 400 + 160 * i, y) for i, word in enumerate(name)], [_box("15.12.2026", 900, y)],
        [_box("Прибув", 1200, y - 45), _box("в", 1350, y - 45), _box("район", 1390, y - 45)],
        [_box("виконання", 1210, y)],
        [_box("завдань", 1190, y + 45), _box("з", 1360, y + 45), _box("навчання", 1400, y + 45)]]
    report = _read_scan(tmp_path, monkeypatch, [
        [_box("1.", 100, 300), _box("ПРИБУЛИ", 150, 300)],
        [_box("Прізвище", 400, 400)], [_box("Дата", 900, 380)], [_box("прибуття", 900, 425)],
        [_box("Куди", 1200, 400), _box("прибув", 1300, 400)],
        *row(515, "ПЕРШИИ", "Перший", "Перший"), *row(650, "ДРУГИИ", "Другий", "Другий"),
    ])

    assert [(change.pib, change.place) for change in report.changes] == [
        (person, "Прибув в район виконання завдань з навчання") for person in (FIRST, SECOND)]


def test_every_unknown_person_of_a_tight_table_is_listed_for_a_manual_check(tmp_path, monkeypatch):
    """Рядки таблиці впритул: дата невідомої людини - не дата сусіда. Дві дати
    одного рядка - одна людина."""
    row = lambda y, *words: [_box(word, x, y) for word, x in zip(words, (400, 560, 900, 1200))]  # noqa: E731
    report = _read_scan(tmp_path, monkeypatch, [
        [_box("1.", 100, 300), _box("ПРИБУЛИ", 150, 300)],
        [_box("ПЕРШИИ", 400, 500), _box("Перший", 560, 500), _box("Перший", 720, 500), _box("15.12.2026", 900, 500)],
        row(550, "НОВИЙ", "Невідомий", "15.12.2026"), row(600, "ІНШИЙ", "Незнаний", "14.12.2026", "15.12.2026"),
    ])

    assert [change.pib for change in report.changes] == [FIRST]
    assert report.manual_rows == ["НОВИЙ Невідомий 15.12.2026", "ІНШИЙ Незнаний 14.12.2026 15.12.2026"]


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


@pytest.mark.parametrize("lines, reason", [
    (["РАПОРТ", "Прошу Вас надати мені відпустку за станом здоров'я"], "це особистий рапорт військовослужбовця"),
    (["РАПОРТ", "Доповідаю про стан справ у підрозділі"], "на скані не знайдено розділів ПРИБУЛИ/ВИБУЛИ"),
])
def test_report_without_sections_says_why_it_is_not_checked(tmp_path, monkeypatch, lines, reason):
    report = _read_scan(tmp_path, monkeypatch, [
        [_box(word, 100 + 260 * i, 300 + 80 * y) for i, word in enumerate(line.split())]
        for y, line in enumerate(lines)])

    assert not report.is_read and report.changes == [] and report.reason.startswith(reason)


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
    # Поганий скан (реальний рапорт медичного пункту 23.12.2026): OCR зіпсував
    # і "змін", і "відбулось".
    assert unit_documents.NO_CHANGES_RE.search(fold("за поточну добу зни не вдбулась."))
    assert not unit_documents.NO_CHANGES_RE.search(fold("за поточну добу прибув 1, не відбув 2"))
    assert unit_documents.kind_by_text("ВІДПУСКНИЙ КВИТОК\nВибув ... Прибув ...") == unit_documents.OTHER_KIND
    # Особистий рапорт (фото в тій самій групі 19, 23 і 24.12.2026) - не
    # щоденний; "мені" в щоденному ("підпорядкованого мені ...") не заважає.
    personal = "РАПОРТ\nПрошу Вас надати мені відпустку за станом здоров'я на строк 30 діб."
    assert unit_documents.kind_by_text(personal) == unit_documents.OTHER_KIND
    for daily in ("РАПОРТ\nДоповідаю, що у підпорядкованого мені взводу відбулися зміни, а саме:",
                  "РАПОРТ\nу підпорядкованому мені взводі за поточну добу змін не відбулося.",
                  "РАПОРТ\nПрошу Вас зарахувати на котлове забезпечення:\n1. ПРИБУЛИ до складу"):
        assert unit_documents.kind_by_text(daily) == unit_documents.REPORT_KIND
    grid = "ВІДОМІСТЬ " + " ".join(f"{day:02d}" for day in range(1, 32)) + " роп воп воп"
    assert unit_documents.kind_by_text(grid) == unit_documents.SCHEDULE_KIND
