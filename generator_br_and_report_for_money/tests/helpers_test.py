import os
import random
import re
import sys
from datetime import datetime, timedelta
from pathlib import Path

sys.path.append(str(Path(__file__).resolve().parent.parent))

import pytest
from colorama import Fore, Style
from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Inches, RGBColor

import constants
import helpers

# -------------------------
# Фікстури
# -------------------------
@pytest.fixture(autouse=True)
def fixed_random_seed():
    random.seed(0)
    yield
    random.seed()


@pytest.fixture
def doc():
    return Document()


# -------------------------
# Прості утилітарні функції
# -------------------------
def test_print_colored_caps(capsys):
    helpers.print_red("err")
    helpers.print_green("ok")
    out = capsys.readouterr().out
    assert "err" in out
    assert "ok" in out


def test_print_red_output(capsys):
    helpers.print_red("Hello")
    out = capsys.readouterr().out
    assert out == Fore.RED + "Hello" + Style.RESET_ALL + "\n"


def test_get_data_with_dates_frame():
    import pandas as pd

    df = pd.DataFrame({'A': [1], 'B': [pd.Timestamp('2025-11-01')], 'C': ['text']})
    rows = helpers.get_data(df, ['A', 'B', 'C'])
    assert rows['rows'][0]['B'] == '01.11.2025'
    assert rows['rows'][0]['A'] == 1
    assert rows['rows'][0]['C'] == 'text'


def test_get_data_date_can_be_empty_true_with_nat():
    import pandas as pd

    df = pd.DataFrame([{"A": pd.NaT, "B": "x"}])
    result = helpers.get_data(df, ["A", "B"], date_can_be_empty=True)
    assert result["rows"] == [{"A": None, "B": "x"}]


def test_get_data_multiple_rows_mixed():
    import pandas as pd

    df = pd.DataFrame([
        {"A": pd.Timestamp(2025, 2, 2), "B": None},
        {"A": None, "B": "text"},
        {"A": 50, "B": pd.Timestamp(2020, 10, 10)},
    ])
    result = helpers.get_data(df, ["A", "B"], date_can_be_empty=True)
    assert result["rows"] == [
        {"A": "02.02.2025", "B": None},
        {"A": None, "B": "text"},
        {"A": 50, "B": "10.10.2020"},
    ]


def test_excel_col_to_index_basic():
    assert helpers.excel_col_to_index('A') == 0
    assert helpers.excel_col_to_index('Z') == 25
    assert helpers.excel_col_to_index('AA') == 26
    assert helpers.excel_col_to_index('AD') == 29


def test_to_date_parsing_and_errors():
    assert helpers.to_date(datetime(2025, 11, 1)) == datetime(2025, 11, 1).date()
    assert helpers.to_date("2025-11-01") == datetime(2025, 11, 1).date()
    assert helpers.to_date("01.11.2025") == datetime(2025, 11, 1).date()
    with pytest.raises(ValueError):
        helpers.to_date(12345)


def test_to_date_strips_stray_whitespace():
    """constants.py (MONEY_REPORT_GENERAL_REFERENCES_LOG_WAR тощо) редагується вручну -
    випадковий пробіл на кінці дати ("08.08.2026 ") - реальна помилка, знайдена
    користувачем (падало з "Невідомий формат або тип дати"), а не привід відхилити
    дату як "невідомий формат"."""
    assert helpers.to_date(" 01.11.2025 ") == datetime(2025, 11, 1).date()
    assert helpers.to_date("01.11.2025 ") == datetime(2025, 11, 1).date()
    assert helpers.to_date(" 2025-11-01") == datetime(2025, 11, 1).date()


def test_convert_to_short_name_basic_and_errors():
    assert helpers.convert_to_short_name("Перший Другий Третій") == "Другий Перший"
    assert isinstance(helpers.convert_to_short_name("В' осьмий  Четвертий  Шостий"), str)
    assert helpers.convert_to_short_name(None) is None

    with pytest.raises(ValueError):
        helpers.convert_to_short_name("OnlyTwoWords")

    assert helpers.convert_to_short_name("Сьомий ВосьмийДесятий") == "Восьмий Сьомий"
    assert helpers.convert_to_short_name("Одинадцятий ДванадцятийТринадцятий") == "Дванадцятий Одинадцятий"
    assert helpers.convert_to_short_name("Чотирнадцятий ШістнадцятийСімнадцятий  ") == "Шістнадцятий Чотирнадцятий"


def test_check_number_file_is_exist():
    assert helpers.check_number_file_is_exist(None) == ""
    assert helpers.check_number_file_is_exist("123") == "№123 "


def _expected_log_war_reference_text(docx_utils_module, reference):
    match = docx_utils_module._LOG_WAR_REFERENCE_RE.search(reference["lines"][0])
    return f"№{match.group(1)} від {docx_utils_module._normalize_log_war_reference_date(match.group(2))}"


def test_resolve_log_war_reference_text_picks_entry_matching_date():
    """Дата на самому початку діапазону ПЕРШОГО реального запису
    constants.MONEY_REPORT_GENERAL_REFERENCES_LOG_WAR резолвиться саме в номер
    справи й дату з ЦЬОГО запису - а не з якогось іншого чи фіксованого значення.
    Очікуваний текст береться напряму з самого constants.py (не дублюється
    літералом), щоб тест не застарівав щоразу, як користувач редагує ці записи
    (нова точка ЖБД щомісяця - звичайна практика)."""
    import formatting.docx_utils as docx_utils_module

    reference = constants.MONEY_REPORT_GENERAL_REFERENCES_LOG_WAR[0]
    expected = _expected_log_war_reference_text(docx_utils_module, reference)

    result = docx_utils_module._resolve_log_war_reference_text(reference["start"])
    assert result == expected


def test_resolve_log_war_reference_text_picks_different_entry_for_later_date():
    """Аналогічно, але бере ДРУГИЙ реальний запис - підтверджує, що функція справді
    вибирає ВІДПОВІДНИЙ запис за датою (а не завжди перший чи останній)."""
    import formatting.docx_utils as docx_utils_module

    if len(constants.MONEY_REPORT_GENERAL_REFERENCES_LOG_WAR) < 2:
        pytest.skip("Потрібно щонайменше 2 реальні записи MONEY_REPORT_GENERAL_REFERENCES_LOG_WAR")

    reference = constants.MONEY_REPORT_GENERAL_REFERENCES_LOG_WAR[1]
    expected = _expected_log_war_reference_text(docx_utils_module, reference)

    result = docx_utils_module._resolve_log_war_reference_text(reference["start"])
    assert result == expected


def test_log_war_reference_recognizes_word_based_genitive_month_date():
    """"lines" деяких реальних записів написані природньою мовою ("26 липня
    2026", родовий відмінок місяця), а не лише цифрами ("26.07.2026") - обидва
    формати мають розпізнаватись однаково, і результат завжди приводиться до
    "DD.MM.YYYY" - падало на реальних даних до цього фікса (AttributeError:
    'NoneType' object has no attribute 'group' - регекс розумів лише цифри)."""
    import formatting.docx_utils as docx_utils_module

    cases = [
        ("№359дск/11 від 3 січня 2027", "№359дск/11 від 03.01.2027"),
        ("№359дск/12 від 23 грудня 2026", "№359дск/12 від 23.12.2026"),
    ]
    for line, expected in cases:
        match = docx_utils_module._LOG_WAR_REFERENCE_RE.search(line)
        assert match is not None, f"регекс не розпізнав рядок: {line!r}"
        result = f"№{match.group(1)} від {docx_utils_module._normalize_log_war_reference_date(match.group(2))}"
        assert result == expected


def test_log_war_reference_recognizes_number_with_space_after_hash():
    """"№ 359дск/8" (з пробілом) розпізнається так само, як "№359дск/7" (без) -
    обидва написання трапляються в реальних записах."""
    import formatting.docx_utils as docx_utils_module

    match = docx_utils_module._LOG_WAR_REFERENCE_RE.search("ЖБД № 359дск/8 від 26.07.2026")
    assert match is not None
    assert match.group(1) == "359дск/8"


def test_resolve_log_war_reference_text_falls_back_when_no_entry_matches(monkeypatch, capsys):
    """Якщо для дати не знайшлось жодного запису (напр. увесь список порожній) -
    повертається заповнювач, а не падіння, з попередженням у консоль."""
    import formatting.docx_utils as docx_utils_module

    monkeypatch.setattr(docx_utils_module, "MONEY_REPORT_GENERAL_REFERENCES_LOG_WAR", [])

    result = docx_utils_module._resolve_log_war_reference_text("01.07.2026")

    assert result == f"№_____ від ___.___.{constants.YEAR}"
    assert "не записано, який журнал бойових дій ведеться 01.07.2026" in capsys.readouterr().out


def test_resolve_log_war_reference_text_skips_entries_without_a_matching_line(monkeypatch):
    """Запис, що покриває дату, але жоден його рядок не містить "№... від ..." -
    пропускається, і пошук іде далі до першого запису з розпізнаним посиланням."""
    import formatting.docx_utils as docx_utils_module

    monkeypatch.setattr(docx_utils_module, "MONEY_REPORT_GENERAL_REFERENCES_LOG_WAR", [
        {"start": "01.07.2026", "end": "31.07.2026", "lines": ["без номера", "теж без номера"]},
        {"start": "01.07.2026", "end": "31.07.2026", "lines": ["ЖБД №359дск/9 від 26.07.2026"]},
    ])

    result = docx_utils_module._resolve_log_war_reference_text("10.07.2026")

    assert result == "№359дск/9 від 26.07.2026"


def test_add_paragraph_with_style_bold_list_ends_exactly_with_a_bold_word():
    """Текст закінчується жирним словом - після нього не лишається звичайного тексту,
    тож цикл розбору жирних слів завершується природно (умова циклу стає хибною)."""
    import formatting.docx_utils as docx_utils_module
    from docx import Document

    doc = Document()
    paragraph = docx_utils_module.add_paragraph_with_style(doc, "Звичайне СЛОВО", bold=["СЛОВО"])

    assert [(run.text, run.bold) for run in paragraph.runs] == [("Звичайне ", False), ("СЛОВО", True)]


def test_generate_combat_log_extract_title_embeds_resolved_reference_text(doc):
    import formatting.docx_utils as docx_utils_module

    reference = constants.MONEY_REPORT_GENERAL_REFERENCES_LOG_WAR[0]
    expected_reference_text = _expected_log_war_reference_text(docx_utils_module, reference)

    docx_utils_module.generate_combat_log_extract_title(doc, reference["start"])

    texts = [p.text for p in doc.paragraphs]
    assert "ВИТЯГ ІЗ ЖУРНАЛУ БОЙОВИХ ДІЙ" in texts
    assert any(f"за номенклатурою {expected_reference_text} року" in text for text in texts)


def test_show_coordinates_masking():
    coords = "36T TT 12345 67890"
    assert "***" in helpers.show_coordinates(True, coords)
    assert helpers.show_coordinates(False, coords) == coords


def test_get_number_br_using_real_constants():
    key = next(iter(constants.NUMBER_OF_DOCUMENTS_BRS_EVERY_WEEK.keys()))
    res = helpers.get_number_br(key)
    assert 'number_documents' in res

    res2 = helpers.get_number_br("not a date")
    assert res2['брг'] == '___' and res2['бат'] == '___'


# -------------------------
# Робота з docx.Document() (реальний, без Dummy-мокапів)
# -------------------------
def test_set_line_spacing_applies_to_all(doc):
    doc.add_paragraph("перший")
    doc.add_paragraph("другий")
    helpers.set_line_spacing(doc, 12)
    for p in doc.paragraphs:
        assert p.paragraph_format.line_spacing.pt == 12


def test_create_or_clear_output_directory(tmp_path):
    base = tmp_path / "out"
    br = base / "br"
    save = base / "br_save"
    extract = base / "extractbr"
    logwar = tmp_path / "logwar"

    for d, f in [(base, "base_file.txt"), (br, "br_file.txt"), (save, "save_file.txt"),
                 (extract, "extract_file.txt"), (logwar, "log_file.txt")]:
        d.mkdir(parents=True, exist_ok=True)
        (d / f).write_text("old data")

    for d in [base, br, save, extract, logwar]:
        assert any(d.rglob("*"))

    helpers.create_or_clear_output_directory(str(base), str(br), str(save), str(extract), str(logwar))

    for d in [base, br, save, extract, logwar]:
        assert d.exists() and d.is_dir()
        for f in d.iterdir():
            if f.is_file():
                pytest.fail(f"Файл {f} не був видалений")


def test_add_paragraph_with_style(doc):
    paragraph = helpers.add_paragraph_with_style(
        doc, "Test text", font_name="Arial", font_size=16, bold=True,
        alignment=WD_ALIGN_PARAGRAPH.CENTER, first_line_indent=20, format_tabs=True
    )

    run = paragraph.runs[0]
    assert run.text == "Test text"
    assert run.font.name == "Arial"
    assert run._element.rPr.rFonts.get(qn('w:eastAsia')) == "Arial"
    assert run.font.size.pt == 16
    assert run.font.bold is True
    assert run.font.color.rgb == RGBColor(0, 0, 0)
    assert paragraph.alignment == WD_ALIGN_PARAGRAPH.CENTER
    assert paragraph.paragraph_format.first_line_indent.pt == 20
    assert paragraph.paragraph_format.line_spacing == 1.0
    assert paragraph.paragraph_format.space_after.pt == 0
    assert paragraph.paragraph_format.space_before.pt == 0

    tab_stops = paragraph.paragraph_format.tab_stops
    sec = doc.sections[0]
    width = Inches(sec.page_width.inches - (sec.left_margin.inches + sec.right_margin.inches))
    tabs = [t.position.inches for t in tab_stops]
    assert any(abs(t - width.inches) < 0.01 for t in tabs)


def test_add_paragraph_with_style_bold_word_list(doc):
    paragraph = helpers.add_paragraph_with_style(doc, "Підрозділ 1 забезпечити готовність резервів", bold=["Підрозділ 1"])
    bold_runs = [r for r in paragraph.runs if r.font.bold]
    assert any(r.text == "Підрозділ 1" for r in bold_runs)


def test_add_paragraph_with_style_heading_level_overrides_style_keep_with_next(doc):
    """Стиль "Heading N" за замовчуванням має keepNext=True (успадковано від базового
    шаблону Word) - без явного False цей абзац "приклеювався" б до наступного вмісту
    (в рапорті - до таблиці), і весь ланцюжок "заголовок+шапка+перший рядок" міг би
    цілком переноситись на нову сторінку, лишаючи порожнє місце на попередній."""
    paragraph = helpers.add_paragraph_with_style(doc, "1. Пункт", heading_level=1)
    assert paragraph.style.name == "Heading 1"
    assert paragraph.style.paragraph_format.keep_with_next is True  # сам стиль - як і був
    assert paragraph.paragraph_format.keep_with_next is False  # але абзац - явно перевизначено


def test_add_custom_heading(doc):
    heading = helpers.add_custom_heading(doc, "head", heading=2, font_size=13)
    assert heading.style.name == "Heading 2"
    assert any(run.text == "head" for run in heading.runs)


def test_set_margins(doc):
    helpers.set_margins(doc, Inches(1), Inches(2), Inches(3), Inches(4))
    for s in doc.sections:
        assert s.top_margin == Inches(1)
        assert s.bottom_margin == Inches(2)
        assert s.left_margin == Inches(3)
        assert s.right_margin == Inches(4)


def test_add_text_for_header_footer(doc):
    helpers.add_text_for_header_and_footer_document_br(doc)
    sec = doc.sections[0]
    assert sec.different_first_page_header_footer is True
    assert sec.header.paragraphs[0].text.strip() == "ДЛЯ СЛУЖБОВОГО КОРИСТУВАННЯ"
    assert sec.footer.paragraphs[0].text.strip() == "ДЛЯ СЛУЖБОВОГО КОРИСТУВАННЯ"
    assert sec.first_page_footer.paragraphs[0].text.strip() == "ДЛЯ СЛУЖБОВОГО КОРИСТУВАННЯ"


def test_add_page_number_header_inserts_centered_page_field(doc):
    helpers.add_page_number_header(doc)
    header_paragraph = doc.sections[0].header.paragraphs[0]
    assert header_paragraph.alignment == WD_ALIGN_PARAGRAPH.CENTER

    xml = header_paragraph._p.xml
    assert 'w:fldCharType="begin"' in xml
    assert 'w:fldCharType="end"' in xml
    assert "PAGE" in xml


def test_add_page_number_header_default_numbers_every_page_including_first(doc):
    helpers.add_page_number_header(doc)
    sec = doc.sections[0]
    assert sec.different_first_page_header_footer is False
    assert "PAGE" in sec.header._element.xml


def test_add_page_number_header_skip_first_page_leaves_first_page_without_number(doc):
    """РЕГРЕСІЯ (рапорт на ДВ): нумерація починається з другої сторінки - перша сторінка
    без номера (окремий порожній колонтитул для першої), сторінки 2+ - з полем PAGE."""
    helpers.add_page_number_header(doc, skip_first_page=True)
    sec = doc.sections[0]
    assert sec.different_first_page_header_footer is True
    assert "PAGE" in sec.header._element.xml
    assert "PAGE" not in sec.first_page_header._element.xml


def test_switch_landscape(doc):
    section = doc.sections[-1]
    assert section.orientation == WD_ORIENT.PORTRAIT
    original_width, original_height = section.page_width, section.page_height

    helpers.switch_landscape(doc)

    section = doc.sections[-1]
    assert section.orientation == WD_ORIENT.LANDSCAPE
    assert section.page_width == original_height
    assert section.page_height == original_width


def _document_of_all_looks():
    document = Document()
    for font_size in (12, 13.5):
        for alignment in (WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.JUSTIFY):
            for indent in (0, 34):
                for bold in (True, False, ["слово"]):
                    helpers.add_paragraph_with_style(document, "Перше слово\tі друге", font_size=font_size, alignment=alignment,
                                                     first_line_indent=indent, bold=bold)
    helpers.add_paragraph_with_style(document, "", heading_level=1)
    helpers.add_paragraph_with_style(document, "звання\tПІБ", format_tabs=True)
    rows = [["1", "Перший\nрядок"], ["2", "Другий"]]
    for options in ({}, {"italic": True, "color_rgb": (255, 0, 0)}, {"body_first_line_bold": False, "body_italic_first_cell": False},
                    {"cell_alignment": WD_ALIGN_PARAGRAPH.CENTER, "auto_number_column_index": 0, "font_size": 10}):
        helpers.create_table(document, ["№", "Текст"], rows, widths_cm=[2, 10], **options)
    return document.element.xml


def test_copied_formatting_is_the_same_as_built_from_scratch(monkeypatch):
    """Однакові абзаци й клітинки отримують копію вже готового оформлення
    (_FORMATS - так утричі швидше): документ має бути той самий, що й без копій."""
    import formatting.docx_utils as docx_utils_module

    class NothingReady(dict):
        def __contains__(self, _key):
            return False

    monkeypatch.setattr(docx_utils_module, "_FORMATS", NothingReady())
    from_scratch = _document_of_all_looks()
    monkeypatch.setattr(docx_utils_module, "_FORMATS", {})

    assert _document_of_all_looks() == from_scratch
    assert _document_of_all_looks() == from_scratch  # тепер усе - лише копії


def test_create_table_full_coverage(doc):
    headers = ["H1", "H2"]

    # Некоректні параметри (довжина widths_cm не збігається з кількістю заголовків)
    result = helpers.create_table(doc, headers=headers, data_rows=[["a", "b"]], widths_cm=[1])
    assert result is None
    assert len(doc.tables) == 0

    doc2 = Document()
    widths_cm = [2, 3]
    data_rows = [["a\nline2", "b"], ["c", "d"]]
    helpers.create_table(doc2, headers=headers, data_rows=data_rows, widths_cm=widths_cm,
                          font_size=10, font_name="Arial", italic=True, color_rgb=(1, 2, 3))

    tbl = doc2.tables[-1]
    for i, h in enumerate(headers):
        assert tbl.rows[0].cells[i].text == h

    for i, w in enumerate(widths_cm):
        for cell in tbl.columns[i].cells:
            assert abs(cell.width.cm - w) < 0.01

    for r, row in enumerate(data_rows, start=1):
        for c, val in enumerate(row):
            cell = tbl.rows[r].cells[c]
            expected_lines = str(val).split('\n')
            assert len(cell.paragraphs) == len(expected_lines)
            for p, expected_line in zip(cell.paragraphs, expected_lines):
                assert p.text == expected_line
                # cell.text = "" (усередині create_table) лишає порожній перший run
                # без шрифту — реальний вміст завжди в останньому доданому run.
                run = p.runs[-1]
                assert run.font.name == "Arial"
                assert run.font.size.pt == 10
                assert run.font.color.rgb == RGBColor(1, 2, 3)
                assert run.font.italic is True


def test_create_table_cell_alignment_centers_all_cells_vertically_too(doc):
    """Коли задано cell_alignment - усі комірки (заголовок і дані, будь-яка колонка)
    центруються і по горизонталі (алгоритм абзацу), і по вертикалі (w:vAlign)."""
    headers = ["H1", "H2"]
    data_rows = [["a", "b\nc"]]
    helpers.create_table(doc, headers=headers, data_rows=data_rows, widths_cm=[2, 3], cell_alignment=WD_ALIGN_PARAGRAPH.CENTER)

    tbl = doc.tables[-1]
    for r in range(2):
        for c in range(2):
            assert 'w:vAlign w:val="center"' in tbl.cell(r, c)._tc.xml


def test_create_table_no_cell_alignment_leaves_vertical_alignment_untouched(doc):
    headers = ["H1", "H2"]
    data_rows = [["a", "b"]]
    helpers.create_table(doc, headers=headers, data_rows=data_rows, widths_cm=[2, 3])

    tbl = doc.tables[-1]
    for r in range(2):
        for c in range(2):
            assert "w:vAlign" not in tbl.cell(r, c)._tc.xml


def test_create_table_cant_split_defaults_to_true(doc):
    """За замовчуванням (як і раніше) кожен рядок таблиці має w:cantSplit - підходить
    для таблиць із короткими рядками (напр. рапорт на додаткову винагороду), де рядок
    не повинен розриватись між сторінками."""
    headers = ["H1", "H2"]
    data_rows = [["a", "b"]]
    helpers.create_table(doc, headers=headers, data_rows=data_rows, widths_cm=[2, 3])

    tbl = doc.tables[-1]
    for row in tbl.rows:
        assert "w:cantSplit" in row._tr.xml


def test_create_table_cant_split_false_allows_row_to_split_across_pages():
    """cant_split=False (Витяги з ЖБД - одна дата, текст на кілька сторінок) не додає
    w:cantSplit - інакше Word не може ні розірвати рядок, ні вмістити його на одну
    сторінку, і замість цього малює порожню сторінку та накладає текст на колонтитул."""
    doc = Document()
    headers = ["H1", "H2"]
    data_rows = [["a", "b"]]
    helpers.create_table(doc, headers=headers, data_rows=data_rows, widths_cm=[2, 3], cant_split=False)

    tbl = doc.tables[-1]
    for row in tbl.rows:
        assert "w:cantSplit" not in row._tr.xml


# -------------------------
# create_table(auto_number_column_index=...) - "№" малює сам Word (numPr), а
# не звичайний текст "1"/"2"/... - підтверджено користувачем (реальний
# приклад): коли в/сл вручну видаляють з таблиці рапорту прямо в Word, номери
# РЕШТИ рядків мають самі зсунутися, що неможливо для звичайного тексту.
# -------------------------
def test_create_table_auto_number_column_cell_has_no_manual_text(doc):
    headers = ["№", "Ім'я"]
    data_rows = [["", "Іванов"], ["", "Петров"], ["", "Сідоров"]]
    helpers.create_table(doc, headers=headers, data_rows=data_rows, widths_cm=[2, 10], auto_number_column_index=0)

    tbl = doc.tables[-1]
    for r in range(1, 4):
        assert tbl.cell(r, 0).text == ""


def test_create_table_auto_number_column_applies_numPr_to_each_data_row(doc):
    headers = ["№", "Ім'я"]
    data_rows = [["", "Іванов"], ["", "Петров"]]
    helpers.create_table(doc, headers=headers, data_rows=data_rows, widths_cm=[2, 10], auto_number_column_index=0)

    tbl = doc.tables[-1]
    num_ids = set()
    for r in (1, 2):
        p = tbl.cell(r, 0).paragraphs[0]
        num_pr = p._p.find(qn('w:pPr') + '/' + qn('w:numPr'))
        assert num_pr is not None
        assert num_pr.find(qn('w:ilvl')).get(qn('w:val')) == "0"
        num_ids.add(num_pr.find(qn('w:numId')).get(qn('w:val')))
    # Обидва рядки ЦІЄЇ таблиці - ОДИН і той самий numId (один список на таблицю).
    assert len(num_ids) == 1


def test_create_table_auto_number_header_row_not_numbered(doc):
    """Лише рядки ДАНИХ отримують numPr - заголовок ("№") лишається звичайним
    текстом, як і для решти заголовків."""
    headers = ["№", "Ім'я"]
    data_rows = [["", "Іванов"]]
    helpers.create_table(doc, headers=headers, data_rows=data_rows, widths_cm=[2, 10], auto_number_column_index=0)

    tbl = doc.tables[-1]
    assert tbl.cell(0, 0).text == "№"
    header_p = tbl.cell(0, 0).paragraphs[0]
    assert header_p._p.find(qn('w:pPr') + '/' + qn('w:numPr')) is None


def test_create_table_auto_number_each_table_gets_its_own_restarting_numid():
    """РЕГРЕСІЯ (перевірено реальним відкриттям у Word через COM,
    ListFormat.ListString): без w:lvlOverride/w:startOverride Word рахує
    ДРУГУ таблицю як ПРОДОВЖЕННЯ першої ("4.","5." замість знову "1.","2."),
    навіть якщо numId - різні, бо обидві посилаються на ТУ САМУ абстрактну
    нумерацію. startOverride=1 на КОЖНОМУ w:num - обов'язковий."""
    doc = Document()
    helpers.create_table(doc, headers=["№", "Ім'я"], data_rows=[["", "a"], ["", "b"]], widths_cm=[2, 10], auto_number_column_index=0)
    helpers.create_table(doc, headers=["№", "Ім'я"], data_rows=[["", "c"]], widths_cm=[2, 10], auto_number_column_index=0)

    tbl1, tbl2 = doc.tables[0], doc.tables[1]
    numid1 = tbl1.cell(1, 0).paragraphs[0]._p.find(qn('w:pPr') + '/' + qn('w:numPr') + '/' + qn('w:numId')).get(qn('w:val'))
    numid2 = tbl2.cell(1, 0).paragraphs[0]._p.find(qn('w:pPr') + '/' + qn('w:numPr') + '/' + qn('w:numId')).get(qn('w:val'))
    assert numid1 != numid2

    numbering = doc.part.numbering_part.element
    num2 = numbering.num_having_numId(int(numid2))
    start_override = num2.find(qn('w:lvlOverride') + '/' + qn('w:startOverride'))
    assert start_override is not None
    assert start_override.get(qn('w:val')) == "1"


def test_create_table_without_auto_number_index_keeps_manual_text(doc):
    """auto_number_column_index=None (за замовчуванням) - жодних змін: звичайний
    текст, як і для будь-якого іншого create_table без цього параметра."""
    headers = ["№", "Ім'я"]
    data_rows = [["1", "Іванов"]]
    helpers.create_table(doc, headers=headers, data_rows=data_rows, widths_cm=[2, 10])

    tbl = doc.tables[-1]
    assert tbl.cell(1, 0).text == "1"
    assert tbl.cell(1, 0).paragraphs[0]._p.find(qn('w:pPr') + '/' + qn('w:numPr')) is None


# -------------------------
# validated_ksp - населений пункт і координати КСП з книги налаштувань
# (колись - питання в терміналі)
# -------------------------
def test_validated_ksp_takes_the_values_from_the_settings_book(capsys):
    city, coords = helpers.validated_ksp("ПЕРШЕ", "36T TT 54321 12345")

    assert (city, coords) == ("ПЕРШЕ", "36T TT 54321 12345")
    assert "КСП: ПЕРШЕ 36T TT 54321 12345" in capsys.readouterr().out


def test_validated_ksp_accepts_dash_apostrophe_and_tidies_spaces_and_case():
    assert helpers.validated_ksp(" Друге-П'яте ", "36t  tt 00001 99999") == ("Друге-П'яте", "36T TT 00001 99999")


@pytest.mark.parametrize("city, coords, problem", [
    ("", "36T TT 12345 67890", "не вказано «Населений пункт КСП»"),
    ("ПЕРШЕ", "", "не вказано «Координати КСП»"),
    ("123", "36T TT 12345 67890", "дозволені лише літери"),
    ("ПЕРШЕ", "36T TT 1234 67890", "потрібен формат MGRS"),
])
def test_validated_ksp_stops_with_an_explanation_where_to_fill_it(city, coords, problem, capsys):
    """Порожньо чи не той формат - зупинка з поясненням (як для інших помилок
    книги налаштувань), а не питання в терміналі."""
    with pytest.raises(SystemExit):
        helpers.validated_ksp(city, coords, settings_path="НАЛАШТУВАННЯ.xlsx")

    out = capsys.readouterr().out
    assert problem in out
    assert "аркуш «Загальні»" in out


# -------------------------
# find_higher_commander (реальний to_date, без моків)
# -------------------------
def test_find_higher_commander_prefers_tvo_range():
    col = "01.11.2025"
    rows_tvo = [{'ПОСАДА': constants.HIGHER_COMMANDER_TITLE, 'Start': '01.11.2025', 'End': '05.11.2025', 'ТВО': True}]
    rows = [{'ПОСАДА': constants.HIGHER_COMMANDER_TITLE}]
    found = helpers.find_higher_commander(rows_tvo, rows, constants.HIGHER_COMMANDER_TITLE, col)
    assert found is not None
    assert found.get('ТВО') is True


def test_find_higher_commander_outside_range_fallback_to_rows():
    date_col = datetime(2025, 1, 10)
    rows_tvo = [{"ПОСАДА": "Командир", "ТВО": True, "Start": datetime(2025, 1, 11), "End": datetime(2025, 1, 20)}]
    rows = [{"ПОСАДА": "Командир", "Name": "Backup"}]
    result = helpers.find_higher_commander(rows_tvo, rows, "Командир", date_col)
    assert result is rows[0]


def test_find_higher_commander_no_tvo_rows_found_in_rows():
    date_col = datetime(2025, 1, 10)
    rows = [{"ПОСАДА": "Командир", "Name": "Real"}]
    result = helpers.find_higher_commander([], rows, "Командир", date_col)
    assert result is rows[0]


def test_find_higher_commander_not_found_anywhere():
    date_col = datetime(2025, 1, 10)
    rows_tvo = [{"ПОСАДА": "Командир", "ТВО": True, "Start": datetime(2025, 2, 1), "End": datetime(2025, 2, 5)}]
    rows = [{"ПОСАДА": "Інша посада"}]
    result = helpers.find_higher_commander(rows_tvo, rows, "Командир", date_col)
    assert result == {}


def test_find_higher_commander_exact_date_edges():
    date_col = datetime(2025, 3, 10)
    rows_tvo = [{"ПОСАДА": "Командир", "ТВО": True, "Start": datetime(2025, 3, 10), "End": datetime(2025, 3, 15)}]
    result = helpers.find_higher_commander(rows_tvo, [], "Командир", date_col)
    assert result is rows_tvo[0]


# -------------------------
# generate_content_br_general (SECTION_LISTS монкіпатчено фейковою секцією -
# раніше тест покладався на те, що тестове значення ПІДРОЗДІЛ реально збігається
# з ключем constants.SECTION_LISTS у ЛОКАЛЬНИХ resources/data.json конкретного
# користувача, що й було справжнім прихованим hardcode'ом реального підрозділу
# в трекованому коді; тепер секція - повністю синтетична, підставлена
# монкіпатчем, тож тест не залежить від того, які підрозділи реально є в
# resources/data.json)
#
# Монкіпатч іде напряму в helpers.generate_content_br_general.__globals__, А
# НЕ через "import content.br_general_catalog as br_catalog" +
# monkeypatch.setattr на цей СВІЖИЙ модуль: кореневий conftest.py евіктить
# content/helpers із sys.modules між проєктами (_COLLIDING_MODULES), тож
# свіжий import тут може дати ІНШИЙ об'єкт модуля, ніж той, на який уже
# посилається helpers.generate_content_br_general.__globals__ (прив'язаний ще
# при колекції файлу helpers_test.py) - монкіпатч на "не той" модуль тоді
# мовчки НЕ впливає на функцію під тестом (KeyError на нібито підставленому
# ключі, підтверджено падінням у повному прогоні всіх 5 проєктів разом,
# невидимо при ізольованому запуску лише цього проєкту). __globals__ - це
# буквально той самий namespace dict, який функція читає, незалежно від
# того, який об'єкт модуля наразі лежить у sys.modules.
# -------------------------
def test_generate_content_br_general_appends_row_to_real_section(monkeypatch):
    section_lists = {"підрозділ1": []}
    monkeypatch.setitem(helpers.generate_content_br_general.__globals__, "SECTION_LISTS", section_lists)
    col = datetime(2025, 11, 1)
    row = {"ПІДРОЗДІЛ": "Підрозділ 1", "ПОСАДА": "Командир роти", "ПІБ": "Перший Перший", col: 100}

    result = helpers.generate_content_br_general(
        rows_with_data=[row],
        col_name=col,
        higher_commander_data={"ПОСАДА": constants.HIGHER_COMMANDER_TITLE},
    )

    assert row in result["підрозділ1"]
    # get_unique_sections_list будує новий словник, але наповнює його з того самого
    # (очищеного й перезаповненого) SECTION_LISTS
    assert row in section_lists["підрозділ1"]


def test_generate_content_br_general_skips_higher_commander(monkeypatch):
    monkeypatch.setitem(helpers.generate_content_br_general.__globals__, "SECTION_LISTS", {"підрозділ1": []})
    col = datetime(2025, 11, 1)
    row = {"ПІДРОЗДІЛ": "Підрозділ 1", "ПОСАДА": constants.HIGHER_COMMANDER_TITLE, "ПІБ": "Комбат", col: 100}

    result = helpers.generate_content_br_general(
        rows_with_data=[row],
        col_name=col,
        higher_commander_data={"ПОСАДА": constants.HIGHER_COMMANDER_TITLE},
    )

    assert row not in result["підрозділ1"]


def test_generate_content_br_general_excludes_enemy_territory_status(monkeypatch):
    monkeypatch.setitem(helpers.generate_content_br_general.__globals__, "SECTION_LISTS", {"підрозділ1": []})
    col = datetime(2025, 11, 1)
    row = {"ПІДРОЗДІЛ": "Підрозділ 1", "ПОСАДА": "Стрілець", "ПІБ": "Перший Перший", col: 100}
    status_lookup = {"ПЕРШИЙ ПЕРШИЙ": "РТГр"}

    result = helpers.generate_content_br_general(
        rows_with_data=[row],
        col_name=col,
        higher_commander_data={"ПОСАДА": constants.HIGHER_COMMANDER_TITLE},
        status_lookup=status_lookup,
    )

    assert row not in result["підрозділ1"]


def test_generate_content_br_general_keeps_non_enemy_territory_status_with_lookup(monkeypatch):
    monkeypatch.setitem(helpers.generate_content_br_general.__globals__, "SECTION_LISTS", {"підрозділ1": []})
    col = datetime(2025, 11, 1)
    row = {"ПІДРОЗДІЛ": "Підрозділ 1", "ПОСАДА": "Стрілець", "ПІБ": "Перший Перший", col: 100}
    status_lookup = {"ПЕРШИЙ ПЕРШИЙ": "БД(СЗ)"}

    result = helpers.generate_content_br_general(
        rows_with_data=[row],
        col_name=col,
        higher_commander_data={"ПОСАДА": constants.HIGHER_COMMANDER_TITLE},
        status_lookup=status_lookup,
    )

    assert row in result["підрозділ1"]


@pytest.mark.parametrize("cell_value", [70, 170])
def test_generate_content_br_general_includes_70_and_170_cell_values(cell_value, monkeypatch):
    """70 і 170 - так само "бойові" дні для щоденного БР, як і 100 (нові точки
    MONEY_REPORT_CATEGORIES) - мають потрапляти в розділ так само, як 100."""
    monkeypatch.setitem(helpers.generate_content_br_general.__globals__, "SECTION_LISTS", {"підрозділ1": []})
    col = datetime(2025, 11, 1)
    row = {"ПІДРОЗДІЛ": "Підрозділ 1", "ПОСАДА": "Стрілець", "ПІБ": "Перший Перший", col: cell_value}

    result = helpers.generate_content_br_general(
        rows_with_data=[row],
        col_name=col,
        higher_commander_data={"ПОСАДА": constants.HIGHER_COMMANDER_TITLE},
    )

    assert row in result["підрозділ1"]


@pytest.mark.parametrize("cell_value,status", [(70, "70_РТГр"), (170, "РТГр_170"), (170, "170_РТГр")])
def test_generate_content_br_general_excludes_70_170_enemy_territory_status(cell_value, status, monkeypatch):
    """Аналог test_generate_content_br_general_excludes_enemy_territory_status для
    точок 70/170 - їхні власні РТГр-категорії ("generate_br": False) теж не
    отримують БР. Категорії - власні, а не з книги налаштувань: назви там задає
    користувач (реальний ОБЛІК.xlsx пише "РТГр_170", колись - "170_РТГр")."""
    catalog_globals = helpers.generate_content_br_general.__globals__
    one_seventy_category = status if cell_value == 170 else "РТГр_170"
    categories = {
        70: {"general": [], "70_РТГр": {"grounds": [], "generate_br": False}, "БД(СЗ)": {"grounds": [], "default": True}},
        170: {"general": [], one_seventy_category: {"grounds": [], "generate_br": False}, "БД(СЗ)": {"grounds": [], "default": True}},
        100: {"general": [], "БД(СЗ)": {"grounds": [], "default": True}},
    }
    monkeypatch.setitem(catalog_globals, "MONEY_REPORT_CATEGORIES", categories)
    monkeypatch.setitem(catalog_globals["resolve_status_category"].__globals__, "MONEY_REPORT_CATEGORIES", categories)
    monkeypatch.setitem(catalog_globals, "SECTION_LISTS", {"підрозділ1": []})
    col = datetime(2025, 11, 1)
    row = {"ПІДРОЗДІЛ": "Підрозділ 1", "ПОСАДА": "Стрілець", "ПІБ": "Перший Перший", col: cell_value}
    status_lookup = {"ПЕРШИЙ ПЕРШИЙ": status}

    result = helpers.generate_content_br_general(
        rows_with_data=[row],
        col_name=col,
        higher_commander_data={"ПОСАДА": constants.HIGHER_COMMANDER_TITLE},
        status_lookup=status_lookup,
    )

    assert row not in result["підрозділ1"]


def test_generate_content_br_general_enemy_territory_exclusion_is_dynamic(monkeypatch):
    """"Дії на території противника" вираховуються ДИНАМІЧНО з "generate_br": False у
    MONEY_REPORT_CATEGORIES (content/br_general_catalog.py::_enemy_territory_categories),
    а не за захардкодженим списком назв - категорія без цього прапорця (чи взагалі
    видалена) за замовчуванням НЕ виключається з БР."""
    import content.br_general_catalog as br_catalog
    import content.money_report_helpers as mrh

    monkeypatch.setattr(br_catalog, "SECTION_LISTS", {"підрозділ1": []})

    def _patch_categories(categories):
        monkeypatch.setattr(br_catalog, "MONEY_REPORT_CATEGORIES", categories)
        monkeypatch.setattr(mrh, "MONEY_REPORT_CATEGORIES", categories)

    _patch_categories({
        100: {
            "general": [],
            "ВОРОЖА": {"grounds": [], "use_brs": False, "generate_br": False},
            "БД(СЗ)": {"grounds": [], "use_brs": True},
        },
    })
    col = datetime(2025, 11, 1)
    excluded_row = {"ПІДРОЗДІЛ": "Підрозділ 1", "ПОСАДА": "Стрілець", "ПІБ": "Другий Другий", col: 100}
    included_row = {"ПІДРОЗДІЛ": "Підрозділ 1", "ПОСАДА": "Стрілець", "ПІБ": "Третій Третій", col: 100}
    status_lookup = {"ДРУГИЙ ДРУГИЙ": "ВОРОЖА", "ТРЕТІЙ ТРЕТІЙ": "БД(СЗ)"}

    result = br_catalog.generate_content_br_general(
        rows_with_data=[excluded_row, included_row],
        col_name=col,
        higher_commander_data={"ПОСАДА": constants.HIGHER_COMMANDER_TITLE},
        status_lookup=status_lookup,
    )

    assert excluded_row not in result["підрозділ1"]
    assert included_row in result["підрозділ1"]

    # Той самий сценарій, але БЕЗ "generate_br" (прапорець прибрано) -
    # "ВОРОЖА" за замовчуванням більше не виключається з БР.
    _patch_categories({
        100: {
            "general": [],
            "ВОРОЖА": {"grounds": [], "use_brs": False},
            "БД(СЗ)": {"grounds": [], "use_brs": True},
        },
    })
    result_without_flag = br_catalog.generate_content_br_general(
        rows_with_data=[excluded_row, included_row],
        col_name=col,
        higher_commander_data={"ПОСАДА": constants.HIGHER_COMMANDER_TITLE},
        status_lookup=status_lookup,
    )

    assert excluded_row in result_without_flag["підрозділ1"]




# -------------------------
# validate_battalion_commander_exists
# -------------------------
def test_validate_battalion_commander_exists_raises_when_missing():
    with pytest.raises(ValueError, match=constants.HIGHER_COMMANDER_TITLE):
        helpers.validate_battalion_commander_exists([{"ПОСАДА": "Щось інше"}], file_path="ОБЛІК.xlsx")


def test_validate_battalion_commander_exists_passes_when_present():
    helpers.validate_battalion_commander_exists([{"ПОСАДА": constants.HIGHER_COMMANDER_TITLE}])


def test_get_prev_general_returns_none_for_unparseable_date():
    assert helpers.get_prev_general("не дата", {"01.11.2025": {}}) is None


def test_get_prev_general_never_returns_the_date_itself():
    """Навіть якщо date_str теж є ключем d (як завжди для реального виклику -
    сьогоднішня дата вже має власний запис) - не має повертати саму себе, лише
    СТРОГО раніший запис."""
    d = {"01.07.2026": {"бат": "87"}, "02.07.2026": {"бат": "90"}}
    assert helpers.get_prev_general("02.07.2026", d) == "01.07.2026"


def test_get_prev_general_skips_entries_with_empty_bat():
    """Записи з порожнім 'бат' - лише заглушки сітки дат (напр. кінець попереднього
    місяця до першого реального щоденного розпорядження) - не рахуються "попереднім"
    розпорядженням, навіть якщо хронологічно раніші."""
    d = {"29.06.2026": {"бат": ""}, "30.06.2026": {"бат": ""}, "01.07.2026": {"бат": "88"}}
    assert helpers.get_prev_general("01.07.2026", d) is None
    assert helpers.get_prev_general("02.07.2026", d) == "01.07.2026"


def test_get_prev_general_picks_most_recent_of_several_earlier_entries():
    d = {"01.07.2026": {"бат": "87"}, "02.07.2026": {"бат": "90"}, "03.07.2026": {"бат": "92"}}
    assert helpers.get_prev_general("03.07.2026", d) == "02.07.2026"


# -------------------------
# get_bat_period_and_variant
# -------------------------
_BAT_MONTH = {
    "01.07.2026": {"бат": "87"},
    "02.07.2026": {"бат": ""},
    "07.07.2026": {"бат": "102"},
    "14.07.2026": {"бат": "121"},
    "21.07.2026": {"бат": "138"},
    "27.07.2026": {"бат": "154"},
    "28.07.2026": {"бат": ""},
    "01.08.2026": {"бат": "1"},
}


def test_get_bat_period_and_variant_first_of_month_starts_same_day():
    """Розпорядження від 1-го числа описує період, що починається того ж дня -
    закінчується датою НАСТУПНОГО фактичного БР бат (07.07), а не умовною межею тижня."""
    period_text, variant_index = helpers.get_bat_period_and_variant("01.07.2026", _BAT_MONTH)
    assert period_text == "з 01.07.2026 по 07.07.2026"
    assert variant_index == 0


def test_get_bat_period_and_variant_mid_month_starts_next_day():
    """Розпорядження не від 1-го числа описує НАСТУПНИЙ період (від наступного дня) -
    до дати НАСТУПНОГО фактичного БР бат."""
    period_text, variant_index = helpers.get_bat_period_and_variant("07.07.2026", _BAT_MONTH)
    assert period_text == "з 08.07.2026 по 14.07.2026"
    assert variant_index == 1


def test_get_bat_period_and_variant_uneven_real_gap_not_forced_to_seven_days():
    """Реальні БР видаються нерівномірно - 21.07 і 27.07 (лише 6 днів), а не 21-28,
    як було б за фіксованою тижневою сіткою."""
    period_text, variant_index = helpers.get_bat_period_and_variant("21.07.2026", _BAT_MONTH)
    assert period_text == "з 22.07.2026 по 27.07.2026"
    assert variant_index == 0


def test_get_bat_period_and_variant_last_bat_of_month_ends_on_last_day():
    """Якщо непустий 'бат' - останній у місяці, період закінчується останнім днем
    місяця (наступного БР бат цього місяця вже немає)."""
    period_text, variant_index = helpers.get_bat_period_and_variant("27.07.2026", _BAT_MONTH)
    assert period_text == "з 28.07.2026 по 31.07.2026"
    assert variant_index == 1


def test_get_bat_period_and_variant_variant_rotates_by_bat_order_not_by_week():
    """Індекс варіанту - порядковий номер серед фактичних БР бат цього місяця (0,1,2,0),
    а не номер тижня - навіть коли між БР менше/більше 7 днів."""
    assert helpers.get_bat_period_and_variant("01.07.2026", _BAT_MONTH)[1] == 0
    assert helpers.get_bat_period_and_variant("07.07.2026", _BAT_MONTH)[1] == 1
    assert helpers.get_bat_period_and_variant("14.07.2026", _BAT_MONTH)[1] == 2
    assert helpers.get_bat_period_and_variant("21.07.2026", _BAT_MONTH)[1] == 0
    assert helpers.get_bat_period_and_variant("27.07.2026", _BAT_MONTH)[1] == 1


def test_get_bat_period_and_variant_ignores_other_months_bat_dates():
    """Пошук наступного/попереднього БР бат обмежений МІСЯЦЕМ col_name - бат з іншого
    місяця (01.08) не впливає на розрахунок для 27.07."""
    period_text, _ = helpers.get_bat_period_and_variant("27.07.2026", _BAT_MONTH)
    assert "08.2026" not in period_text


# -------------------------
# get_bat_order_ending_on (пункт 6 щотижневого витягу з ЖБД)
# -------------------------
def test_get_bat_order_ending_on_mid_month_is_previous_bat():
    """Посеред місяця період попереднього БР закінчується датою нового: витяг
    за 07.07 звітує про БР від 01.07 (з 01.07 по 07.07)."""
    assert helpers.get_bat_order_ending_on("07.07.2026", _BAT_MONTH) == "01.07.2026"
    assert helpers.get_bat_order_ending_on("27.07.2026", _BAT_MONTH) == "21.07.2026"


def test_get_bat_order_ending_on_last_day_of_month_is_last_bat():
    """Період останнього БР місяця (27.07 - з 28.07 по 31.07) закінчується
    останнім днем місяця, хоча нового БР цього дня немає."""
    assert helpers.get_bat_order_ending_on("31.07.2026", _BAT_MONTH) == "27.07.2026"


def test_get_bat_order_ending_on_first_of_next_month_is_none():
    """БР від 01.08 починає новий період того ж дня, а період останнього БР
    липня закінчився 31.07 - звіт про нього належить витягу за 31.07, а не за
    01.08 (пункт 6 витягу за 01.08 порожній)."""
    assert helpers.get_bat_order_ending_on("01.08.2026", _BAT_MONTH) is None


def test_get_bat_order_ending_on_day_inside_period_is_none():
    assert helpers.get_bat_order_ending_on("02.07.2026", _BAT_MONTH) is None
    assert helpers.get_bat_order_ending_on("30.07.2026", _BAT_MONTH) is None


def test_get_bat_order_ending_on_none_without_earlier_bat_or_for_bad_date():
    assert helpers.get_bat_order_ending_on("01.07.2026", _BAT_MONTH) is None
    assert helpers.get_bat_order_ending_on("не дата", _BAT_MONTH) is None


# -------------------------
# excel_reader - файлові фолбеки, відсутній аркуш
# -------------------------
def test_find_file_with_any_extension_returns_original_if_exists(tmp_path):
    f = tmp_path / "data.xlsx"
    f.write_text("x")
    assert helpers.find_file_with_any_extension(str(f)) == str(f)


def test_find_file_with_any_extension_falls_back_to_other_extension(tmp_path, capsys):
    xlsm_path = tmp_path / "data.xlsm"
    xlsm_path.write_text("x")

    result = helpers.find_file_with_any_extension(str(tmp_path / "data.xlsx"))

    assert result == str(xlsm_path)
    assert "не знайдено" in capsys.readouterr().out


def test_find_file_with_any_extension_raises_when_no_extension_matches(tmp_path):
    with pytest.raises(FileNotFoundError):
        helpers.find_file_with_any_extension(str(tmp_path / "nope.xlsx"))


def test_resolve_sheet_name_raises_when_no_sheet_matches(tmp_path):
    import utils.excel_reader as excel_reader_module
    from openpyxl import Workbook

    path = tmp_path / "book.xlsx"
    wb = Workbook()
    wb.active.title = "СтороннійАркуш"
    wb.save(str(path))

    with pytest.raises(ValueError, match="не знайдено жодного"):
        excel_reader_module._resolve_sheet_name(str(path), "НеІснуючийАркуш", "openpyxl")


def test_read_optional_datafile_returns_empty_list_when_file_missing(tmp_path, capsys):
    result = helpers.read_optional_datafile(str(tmp_path / "missing.xlsx"), "Sheet1", ["A"])
    assert result == []


def test_read_optional_datafile_returns_empty_list_when_sheet_missing_and_allowed(tmp_path, capsys):
    """sheet_can_be_missing=True: файл є, але шуканого аркуша (і жодного запасного)
    у ньому немає - ValueError від _resolve_sheet_name перехоплюється, а не падає
    назовні (сама відсутність аркуша - очікуваний стан, напр. "ТВО" у файлі, який
    зберіг сусідній проєкт, що про ТВО не знає)."""
    from openpyxl import Workbook

    path = tmp_path / "book.xlsx"
    wb = Workbook()
    wb.active.title = "СтороннійАркуш"
    wb.save(str(path))

    result = helpers.read_optional_datafile(str(path), "НеІснуючийАркуш", ["A"], sheet_can_be_missing=True)

    assert result == []
    assert "не знайдено" in capsys.readouterr().out


def test_read_optional_datafile_reraises_when_sheet_missing_and_not_allowed(tmp_path):
    """sheet_can_be_missing=False (за замовчуванням) - та сама відсутність аркуша
    ЛИШАЄТЬСЯ помилкою, а не мовчки ігнорується (відсутність очікуваного
    аркуша тут якраз і означає зіпсований/не той файл)."""
    from openpyxl import Workbook

    path = tmp_path / "book.xlsx"
    wb = Workbook()
    wb.active.title = "СтороннійАркуш"
    wb.save(str(path))

    with pytest.raises(ValueError, match="не знайдено жодного"):
        helpers.read_optional_datafile(str(path), "НеІснуючийАркуш", ["A"])


def test_detect_personel_list_columns_letters_raises_when_no_date_columns_for_month(tmp_path):
    import utils.excel_reader as excel_reader_module
    from openpyxl import Workbook
    from datetime import datetime as dt

    path = tmp_path / "oblik.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.title = "Аркуш1"
    ws.append(["ПІДРОЗДІЛ", "ПОСАДА", "ЗВАННЯ", "ПІБ", dt(2026, 5, 1)])
    wb.save(str(path))

    with pytest.raises(ValueError, match="не знайдено колонок з датами"):
        excel_reader_module.detect_personel_list_columns_letters(str(path), "Аркуш1", "07", "2026")


def test_detect_personel_list_columns_letters_detects_point_10_pidstavy_column(tmp_path):
    """РЕГРЕСІЯ (реальний випадок користувача): "ПІДСТАВИ 10К" (constants.
    MONEY_REPORT_CATEGORIES[10]["ЖИТТЄДІЯЛЬНІСТЬ"]["column_basis_from_tracking"])
    додали в логіку _build_categories, але забули додати в
    OPTIONAL_PERSONEL_COLUMN_NAMES - без цього колонка
    взагалі НЕ читається з файлу (хоч сама логіка її використання коректна),
    тож підстава для пункту 10 мовчки не потрапляла в жоден рапорт, хоч
    клітинка в реальному ОБЛІК.xlsx була заповнена."""
    import utils.excel_reader as excel_reader_module
    from openpyxl import Workbook
    from datetime import datetime as dt

    path = tmp_path / "oblik.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.title = "Аркуш1"
    ws.append(["ПІДРОЗДІЛ", "ПОСАДА", "ЗВАННЯ", "ПІБ", dt(2026, 7, 1), "ПІДСТАВИ 10К"])
    wb.save(str(path))

    letters = excel_reader_module.detect_personel_list_columns_letters(str(path), "Аркуш1", "07", "2026")

    assert letters == ["A", "B", "C", "D", "E", "F"]


# -------------------------
# br_general_catalog - пропуск секції без шаблону
# -------------------------
def test_get_content_log_general_extract_log_war_skips_section_without_data():
    result = helpers.get_content_log_general_extract_log_war(
        section_lists={"Підрозділ 1": []},
        paragraph_map={"Підрозділ 1": "Шаблон {unit} {city} ({coordinates}):"},
        city="НАЗВА",
        coordinates="36T TT 12345 67890",
    )
    assert result == ""


# -------------------------
# excel_reader.read_optional_pridani_sheet - опційний аркуш "ПРИДАНІ"
# -------------------------
def _write_pridani_xlsx(path, header, rows, sheet_name="ПРИДАНІ"):
    from openpyxl import Workbook

    wb = Workbook()
    ws = wb.active
    ws.title = sheet_name
    ws.append(header)
    for row in rows:
        ws.append(row)
    wb.save(str(path))
    return str(path)


def test_read_optional_pridani_sheet_returns_empty_when_sheet_missing(tmp_path):
    import utils.excel_reader as excel_reader_module

    path = _write_pridani_xlsx(
        tmp_path / "ПРИДАНІ.xlsx",
        ["ПРИДАНИЙ ДО", "ВІЙСЬКОВЕ ЗВАННЯ", "ПІБ", datetime(2026, 7, 1)],
        [["Підрозділ 1", "сержант", "Перший Перший", 100]],
        sheet_name="СтороннійАркуш",
    )

    result = excel_reader_module.read_optional_pridani_sheet(path, "ПРИДАНІ", "07", "2026")

    assert result == []


def test_read_optional_pridani_sheet_returns_empty_when_no_pib_column(tmp_path):
    import utils.excel_reader as excel_reader_module

    path = _write_pridani_xlsx(
        tmp_path / "ПРИДАНІ.xlsx",
        ["ПРИДАНИЙ ДО", "ВІЙСЬКОВЕ ЗВАННЯ", datetime(2026, 7, 1)],
        [["Підрозділ 1", "сержант", 100]],
    )

    result = excel_reader_module.read_optional_pridani_sheet(path, "ПРИДАНІ", "07", "2026")

    assert result == []


def test_read_optional_pridani_sheet_returns_empty_when_no_matching_date_columns(tmp_path):
    import utils.excel_reader as excel_reader_module

    path = _write_pridani_xlsx(
        tmp_path / "ПРИДАНІ.xlsx",
        ["ПРИДАНИЙ ДО", "ВІЙСЬКОВЕ ЗВАННЯ", "ПІБ", datetime(2026, 6, 1)],
        [["Підрозділ 1", "сержант", "Перший Перший", 100]],
    )

    result = excel_reader_module.read_optional_pridani_sheet(path, "ПРИДАНІ", "07", "2026")

    assert result == []


def test_read_optional_pridani_sheet_skips_rows_with_blank_pib(tmp_path):
    import utils.excel_reader as excel_reader_module

    path = _write_pridani_xlsx(
        tmp_path / "ПРИДАНІ.xlsx",
        ["ПРИДАНИЙ ДО", "ВІЙСЬКОВЕ ЗВАННЯ", "ПІБ", datetime(2026, 7, 1)],
        [
            ["Підрозділ 1", "сержант", "Перший Перший", 100],
            ["Підрозділ 1", "матрос", None, 100],
        ],
    )

    result = excel_reader_module.read_optional_pridani_sheet(path, "ПРИДАНІ", "07", "2026")

    assert len(result) == 1
    assert result[0]["ПІБ"] == "Перший Перший"


def test_read_optional_pridani_sheet_skips_rows_with_whitespace_only_pib(tmp_path):
    """ПІБ із самих пробілів після strip() - порожнє ім'я, така людина не потрапляє в результат."""
    import utils.excel_reader as excel_reader_module

    path = _write_pridani_xlsx(
        tmp_path / "ПРИДАНІ.xlsx",
        ["ПРИДАНИЙ ДО", "ВІЙСЬКОВЕ ЗВАННЯ", "ПІБ", datetime(2026, 7, 1)],
        [
            ["Підрозділ 1", "сержант", "Перший Перший", 100],
            ["Підрозділ 1", "матрос", "   ", 100],
        ],
    )

    result = excel_reader_module.read_optional_pridani_sheet(path, "ПРИДАНІ", "07", "2026")

    assert [row["ПІБ"] for row in result] == ["Перший Перший"]


# -------------------------
# "ПІДРОЗДІЛ" приданого - РЕГРЕСІЯ (виявлено користувачем на реальному
# прикладі): колонка "до якого підрозділу прикріплено" зараз у реальному
# файлі називається "В ЯКОМУ ПІДРОЗДІЛІ", а не "ПРИДАНИЙ ДО" - з пошуком лише
# буквального "ПРИДАНИЙ ДО" ця колонка НІКОЛИ не знаходилась, "ПІДРОЗДІЛ"
# виходив порожнім для КОЖНОГО приданого, і жоден з них не потрапляв у жодну
# секцію БР/ЖБД (навіть з "Так" на "Додати приданий особовий склад?").
# -------------------------
def test_read_optional_pridani_sheet_reads_pidrozdil_from_current_header_name(tmp_path):
    """Актуальна назва колонки в реальному файлі - "В ЯКОМУ ПІДРОЗДІЛІ"."""
    import utils.excel_reader as excel_reader_module

    path = _write_pridani_xlsx(
        tmp_path / "ПРИДАНІ.xlsx",
        ["ПІДРОЗДІЛ", "В ЯКОМУ ПІДРОЗДІЛІ", "ВІЙСЬКОВЕ ЗВАННЯ", "ПІБ", datetime(2026, 7, 1)],
        [["Підрозділ походження", "2РМП", "сержант", "Перший Перший", 100]],
    )

    result = excel_reader_module.read_optional_pridani_sheet(path, "ПРИДАНІ", "07", "2026")

    assert result[0]["ПІДРОЗДІЛ"] == "2РМП"


def test_read_optional_pridani_sheet_still_reads_pidrozdil_from_legacy_header_name(tmp_path):
    """Стара назва "ПРИДАНИЙ ДО" (якщо файл і далі так називає колонку) і далі
    підтримується - жодного з двох написань не прибрано."""
    import utils.excel_reader as excel_reader_module

    path = _write_pridani_xlsx(
        tmp_path / "ПРИДАНІ.xlsx",
        ["ПРИДАНИЙ ДО", "ВІЙСЬКОВЕ ЗВАННЯ", "ПІБ", datetime(2026, 7, 1)],
        [["АЛЬФА", "сержант", "Перший Перший", 100]],
    )

    result = excel_reader_module.read_optional_pridani_sheet(path, "ПРИДАНІ", "07", "2026")

    assert result[0]["ПІДРОЗДІЛ"] == "АЛЬФА"


def test_read_optional_pridani_sheet_pidrozdil_blank_when_neither_header_present(tmp_path):
    """Жодної з двох назв колонки немає - "ПІДРОЗДІЛ" порожній (як і раніше), а
    не падає помилкою - приданий особовий склад просто не згрупується в жодну
    секцію БР, як і зараз."""
    import utils.excel_reader as excel_reader_module

    path = _write_pridani_xlsx(
        tmp_path / "ПРИДАНІ.xlsx",
        ["ВІЙСЬКОВЕ ЗВАННЯ", "ПІБ", datetime(2026, 7, 1)],
        [["сержант", "Перший Перший", 100]],
    )

    result = excel_reader_module.read_optional_pridani_sheet(path, "ПРИДАНІ", "07", "2026")

    assert result[0]["ПІДРОЗДІЛ"] == ""


def test_get_content_log_general_extract_log_war_skips_section_without_template():
    result = helpers.get_content_log_general_extract_log_war(
        section_lists={"невідома_секція": [{"ЗВАННЯ": "сержант", "ПІБ": "Перший"}]},
        paragraph_map={},
        city="НАЗВА",
        coordinates="36T TT 12345 67890",
    )
    assert result == ""


def test_get_catalog_log_general_extract_log_war_builds_from_store():
    store = {"Підрозділ 1": "Шаблон {unit} {city} ({coordinates}):"}
    result = helpers.get_catalog_log_general_extract_log_war(
        section_lists={"Підрозділ 1": [{"ЗВАННЯ": "сержант", "ПІБ": "Перший Перший"}]},
        store=store,
        city="НАЗВА",
        coordinates="36T TT 12345 67890",
    )
    assert "Перший Перший" in result
    assert "НАЗВА" in result


# -------------------------
# docx_utils - взаємодія з відкритим Word (_close_word_documents_under) та
# повторні спроби видалення (_rmtree_retry), через публічний
# create_or_clear_output_directory
# -------------------------
def _br_output_dirs(base):
    return str(base), str(base / "br"), str(base / "br_save"), str(base / "extractbr"), str(base / "logwar")


def test_create_or_clear_output_directory_word_com_unavailable(tmp_path, monkeypatch):
    monkeypatch.setitem(sys.modules, "win32com.client", None)
    base = tmp_path / "out"
    base.mkdir()

    helpers.create_or_clear_output_directory(*_br_output_dirs(base))

    assert base.exists()


def test_create_or_clear_output_directory_word_not_running(tmp_path, monkeypatch):
    import pythoncom
    import win32com.client

    monkeypatch.setattr(pythoncom, "CoInitialize", lambda: None)
    monkeypatch.setattr(pythoncom, "CoUninitialize", lambda: None)

    def _raise(name):
        raise Exception("Word.Application не запущено")

    monkeypatch.setattr(win32com.client, "GetActiveObject", _raise)

    base = tmp_path / "out"
    base.mkdir()

    helpers.create_or_clear_output_directory(*_br_output_dirs(base))

    assert base.exists()


class _FakeBRWordDoc:
    def __init__(self, full_name):
        self.FullName = full_name
        self.closed_with = None

    def Close(self, SaveChanges=False):
        self.closed_with = SaveChanges


class _BrokenBRWordDoc:
    @property
    def FullName(self):
        raise RuntimeError("помилка COM при читанні шляху")


def test_create_or_clear_output_directory_closes_matching_word_docs(tmp_path, monkeypatch, capsys):
    import pythoncom
    import win32com.client

    base = tmp_path / "out"
    base.mkdir()
    target_file = base / "report.docx"
    target_file.write_text("x")

    matching_doc = _FakeBRWordDoc(str(target_file))
    unrelated_doc = _FakeBRWordDoc(str(tmp_path / "other" / "unrelated.docx"))
    broken_doc = _BrokenBRWordDoc()

    class FakeWordApp:
        Documents = [matching_doc, broken_doc, unrelated_doc]

    monkeypatch.setattr(pythoncom, "CoInitialize", lambda: None)
    monkeypatch.setattr(pythoncom, "CoUninitialize", lambda: None)
    monkeypatch.setattr(win32com.client, "GetActiveObject", lambda name: FakeWordApp())

    helpers.create_or_clear_output_directory(*_br_output_dirs(base))

    assert matching_doc.closed_with is False
    assert unrelated_doc.closed_with is None
    assert "Закриваю відкритий у Word файл" in capsys.readouterr().out


def test_create_or_clear_output_directory_retries_then_succeeds(tmp_path, monkeypatch):
    import formatting.docx_utils as docx_utils_module

    base = tmp_path / "out"
    base.mkdir()
    (base / "old.txt").write_text("x")

    real_rmtree = docx_utils_module.shutil.rmtree
    call_count = {"n": 0}

    def flaky_rmtree(path):
        call_count["n"] += 1
        if call_count["n"] == 1:
            raise PermissionError("заблоковано")
        return real_rmtree(path)

    monkeypatch.setattr(docx_utils_module.shutil, "rmtree", flaky_rmtree)
    monkeypatch.setattr(docx_utils_module.time, "sleep", lambda s: None)

    helpers.create_or_clear_output_directory(*_br_output_dirs(base))

    assert base.exists()
    assert call_count["n"] >= 2


def test_create_or_clear_output_directory_raises_after_all_retries_fail(tmp_path, monkeypatch):
    import formatting.docx_utils as docx_utils_module

    base = tmp_path / "out"
    base.mkdir()
    (base / "old.txt").write_text("x")

    def always_fails(path):
        raise PermissionError("завжди заблоковано")

    monkeypatch.setattr(docx_utils_module.shutil, "rmtree", always_fails)
    monkeypatch.setattr(docx_utils_module.time, "sleep", lambda s: None)

    with pytest.raises(PermissionError, match="Не вдалось видалити"):
        helpers.create_or_clear_output_directory(*_br_output_dirs(base))


def test_rmtree_retry_with_zero_attempts_leaves_the_directory_untouched(tmp_path):
    """attempts=0 - жодної спроби видалення: цикл не виконується, папка лишається."""
    import formatting.docx_utils as docx_utils_module

    target = tmp_path / "keep"
    target.mkdir()

    docx_utils_module._rmtree_retry(str(target), attempts=0)

    assert target.is_dir()


def test_create_or_clear_output_directory_creates_everything_when_nothing_exists(tmp_path, monkeypatch):
    """Жодної з папок ще немає - нічого не видаляється, усі створюються з нуля."""
    monkeypatch.setitem(sys.modules, "win32com.client", None)
    base = tmp_path / "out"

    helpers.create_or_clear_output_directory(*_br_output_dirs(base))

    for directory in (base, base / "br", base / "br_save", base / "extractbr", base / "logwar"):
        assert directory.is_dir()


def test_save_docx_safely_with_zero_attempts_never_saves(tmp_path, monkeypatch):
    """attempts=0 - цикл збереження не виконується, файл не записується."""
    import formatting.docx_utils as docx_utils_module

    monkeypatch.setattr(docx_utils_module, "_close_word_document_if_open", lambda path: None)

    class RecordingDoc:
        def __init__(self):
            self.saved_paths = []

        def save(self, path):
            self.saved_paths.append(path)

    doc = RecordingDoc()
    docx_utils_module.save_docx_safely(doc, str(tmp_path / "report.docx"), attempts=0)

    assert doc.saved_paths == []


# -------------------------
# save_docx_safely / _close_word_document_if_open (рапорт на дод. винагороду -
# ізольовано від _close_word_documents_under, бо закриває лише ОДИН точний файл)
# -------------------------
def test_close_word_document_if_open_word_com_unavailable(tmp_path, monkeypatch):
    import formatting.docx_utils as docx_utils_module

    monkeypatch.setitem(sys.modules, "win32com.client", None)
    docx_utils_module._close_word_document_if_open(str(tmp_path / "report.docx"))


def test_close_word_document_if_open_word_not_running(monkeypatch):
    import pythoncom
    import win32com.client
    import formatting.docx_utils as docx_utils_module

    monkeypatch.setattr(pythoncom, "CoInitialize", lambda: None)
    monkeypatch.setattr(pythoncom, "CoUninitialize", lambda: None)

    def _raise(name):
        raise Exception("Word.Application не запущено")

    monkeypatch.setattr(win32com.client, "GetActiveObject", _raise)

    docx_utils_module._close_word_document_if_open("report.docx")


def test_close_word_document_if_open_closes_only_exact_match(tmp_path, monkeypatch, capsys):
    import pythoncom
    import win32com.client
    import formatting.docx_utils as docx_utils_module

    target_file = tmp_path / "report.docx"
    target_file.write_text("x")

    matching_doc = _FakeBRWordDoc(str(target_file))
    unrelated_doc = _FakeBRWordDoc(str(tmp_path / "other.docx"))
    broken_doc = _BrokenBRWordDoc()

    class FakeWordApp:
        Documents = [matching_doc, broken_doc, unrelated_doc]

    monkeypatch.setattr(pythoncom, "CoInitialize", lambda: None)
    monkeypatch.setattr(pythoncom, "CoUninitialize", lambda: None)
    monkeypatch.setattr(win32com.client, "GetActiveObject", lambda name: FakeWordApp())

    docx_utils_module._close_word_document_if_open(str(target_file))

    assert matching_doc.closed_with is False
    assert unrelated_doc.closed_with is None
    assert "Закриваю відкритий у Word файл" in capsys.readouterr().out


def test_save_docx_safely_succeeds_first_try(tmp_path, monkeypatch):
    import formatting.docx_utils as docx_utils_module

    monkeypatch.setattr(docx_utils_module, "_close_word_document_if_open", lambda path: None)

    class FakeDoc:
        def __init__(self):
            self.saved_to = None

        def save(self, path):
            self.saved_to = path

    doc = FakeDoc()
    target = str(tmp_path / "report.docx")
    docx_utils_module.save_docx_safely(doc, target)

    assert doc.saved_to == target


def test_save_docx_safely_retries_then_succeeds(monkeypatch):
    import formatting.docx_utils as docx_utils_module

    monkeypatch.setattr(docx_utils_module, "_close_word_document_if_open", lambda path: None)
    monkeypatch.setattr(docx_utils_module.time, "sleep", lambda s: None)

    call_count = {"n": 0}

    class FlakyDoc:
        def save(self, path):
            call_count["n"] += 1
            if call_count["n"] == 1:
                raise PermissionError("заблоковано")

    docx_utils_module.save_docx_safely(FlakyDoc(), "report.docx")

    assert call_count["n"] >= 2


def test_save_docx_safely_raises_after_all_retries_fail(monkeypatch):
    import formatting.docx_utils as docx_utils_module

    monkeypatch.setattr(docx_utils_module, "_close_word_document_if_open", lambda path: None)
    monkeypatch.setattr(docx_utils_module.time, "sleep", lambda s: None)

    class AlwaysFailsDoc:
        def save(self, path):
            raise PermissionError("завжди заблоковано")

    with pytest.raises(PermissionError, match="Не вдалось зберегти"):
        docx_utils_module.save_docx_safely(AlwaysFailsDoc(), "report.docx")


# -------------------------
# generate_content_br - підрозділ, для якого немає абзацу
# -------------------------
def test_generate_content_br_returns_early_for_unknown_section(doc):
    from generator_br_and_report_for_money.generators.generate_documents_br_every_day import generate_content_br

    before = len(doc.paragraphs)
    generate_content_br(doc, "невідома_секція_якої_немає", [{"ЗВАННЯ": "сержант", "ПІБ": "Перший"}], {"підрозділ1": "Абзац."})

    assert len(doc.paragraphs) == before


# -------------------------
# constants - етап більше не обирається на старті: завжди resources/ і output/ проєкту
# -------------------------
def test_constants_always_uses_project_resources_and_output(monkeypatch):
    """Колись "Відкрити папку проєкту (з папками етапів)?" на старті перемикало
    ОБЛІК.xlsx і output/ на папку етапу. Тепер етап - лише копія наприкінці
    (sync/stage_folder.py), а constants.py завжди читає resources/ проєкту.
    Модуль виконується ізольовано за шляхом до файлу - без sys.modules і без
    впливу на інші тести (див. коментар у кореневому conftest.py)."""
    import importlib.util
    import os as os_module
    import utils.excel_reader as excel_reader_module

    monkeypatch.delenv("SKIP_CONSTANTS_INTERACTIVE_PROMPTS", raising=False)
    detected_for = []

    def fake_detect(file_name, sheet_name, month, year):
        detected_for.append(file_name)
        return ["A", "B"]

    monkeypatch.setattr(excel_reader_module, "detect_personel_list_columns_letters", fake_detect)

    constants_path = str(Path(__file__).resolve().parent.parent / "constants.py")
    spec = importlib.util.spec_from_file_location("generator_br_and_report_for_money_constants_for_project_dirs_test", constants_path)
    br_constants = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(br_constants)

    assert detected_for == [os_module.path.join("resources", "ОБЛІК.xlsx")]
    assert br_constants.PERSONEL_LIST_COLUMNS_LETTERS == ["A", "B"]
    assert br_constants.OUTPUT_DIR == "output"
    assert not hasattr(br_constants, "STAGE_DIR")


# -------------------------
# sync/stage_folder.py - "Зберегти resources та output в іншій папці?" наприкінці.
# ІЗОЛЬОВАНО від реального generator_br_and_report_for_money/resources (фейковий
# project_dir) - інакше тест залежав би від того, що САМЕ зараз лежить у
# реальних resources/ користувача.
# -------------------------
def _fake_project(tmp_path):
    project_dir = tmp_path / "project"
    (project_dir / "resources" / "changes" / "10").mkdir(parents=True)
    (project_dir / "resources" / "ОБЛІК.xlsx").write_bytes(b"oblik")
    (project_dir / "resources" / "НАЛАШТУВАННЯ.xlsx").write_bytes(b"settings")
    (project_dir / "resources" / "~$ОБЛІК.xlsx").write_bytes(b"excel lock")
    (project_dir / "resources" / "changes" / "10" / "prev_10_ОБЛІК.xlsx").write_bytes(b"prev")
    (project_dir / "output" / "br").mkdir(parents=True)
    (project_dir / "output" / "br" / "№1 ЩОДЕННА 01.12.2026.docx").write_bytes(b"br")
    return project_dir


def test_next_stage_folder_starts_with_first_stage(tmp_path):
    import sync.stage_folder as stage_folder_module

    (tmp_path / "інша папка").mkdir()
    (tmp_path / "5 етап.txt").write_text("не папка", encoding="utf-8")

    assert stage_folder_module.next_stage_folder(str(tmp_path)) == str(tmp_path / "1 етап")


def test_next_stage_folder_continues_after_the_largest_number(tmp_path):
    import sync.stage_folder as stage_folder_module

    for name in ("1 етап", "3 етап", "2 change"):
        (tmp_path / name).mkdir()

    assert stage_folder_module.next_stage_folder(str(tmp_path)) == str(tmp_path / "4 етап")


def test_save_resources_and_output_copies_both_into_a_new_stage(tmp_path):
    """resources/ (з книгою налаштувань і підпапками) та output/ - цілком, у
    нову папку наступного етапу; замок Excel "~$..." не копіюється, а
    попередні етапи лишаються як були."""
    import sync.stage_folder as stage_folder_module

    project_dir = _fake_project(tmp_path)
    destination = tmp_path / "листопад"
    (destination / "1 етап").mkdir(parents=True)
    (destination / "1 етап" / "старе.txt").write_text("перший етап", encoding="utf-8")

    stage_dir = stage_folder_module.save_resources_and_output_to_stage(str(destination), str(project_dir))

    assert stage_dir == str(destination / "2 етап")
    stage = destination / "2 етап"
    assert (stage / "resources" / "ОБЛІК.xlsx").read_bytes() == b"oblik"
    assert (stage / "resources" / "НАЛАШТУВАННЯ.xlsx").read_bytes() == b"settings"
    assert (stage / "resources" / "changes" / "10" / "prev_10_ОБЛІК.xlsx").read_bytes() == b"prev"
    assert (stage / "output" / "br" / "№1 ЩОДЕННА 01.12.2026.docx").read_bytes() == b"br"
    assert not (stage / "resources" / "~$ОБЛІК.xlsx").exists()
    assert os.listdir(destination / "1 етап") == ["старе.txt"]
    assert (project_dir / "resources" / "ОБЛІК.xlsx").exists()  # проєкт не чіпається


def test_save_into_a_chosen_stage_folder_creates_the_next_one_beside_it(tmp_path):
    """Обрано саму папку етапу ('1 етап') - новий етап поряд, а не всередині неї."""
    import sync.stage_folder as stage_folder_module

    project_dir = _fake_project(tmp_path)
    (tmp_path / "листопад" / "1 етап").mkdir(parents=True)

    stage_dir = stage_folder_module.save_resources_and_output_to_stage(
        str(tmp_path / "листопад" / "1 етап") + os.sep, str(project_dir),
    )

    assert stage_dir == str(tmp_path / "листопад" / "2 етап")


def test_save_without_resources_and_output_creates_nothing(tmp_path):
    import sync.stage_folder as stage_folder_module

    (tmp_path / "project").mkdir()
    destination = tmp_path / "листопад"
    destination.mkdir()

    assert stage_folder_module.save_resources_and_output_to_stage(str(destination), str(tmp_path / "project")) is None
    assert os.listdir(destination) == []


def test_prompt_save_to_stage_folder_answer_no_does_nothing(tmp_path, monkeypatch):
    import sync.stage_folder as stage_folder_module

    monkeypatch.setattr(stage_folder_module, "_ask_yes_no", lambda *_args: False)
    monkeypatch.setattr(stage_folder_module, "pick_folder", lambda *_args, **_kwargs: pytest.fail("папку не мали питати"))

    stage_folder_module.prompt_save_to_stage_folder(str(_fake_project(tmp_path)))


def test_prompt_save_to_stage_folder_without_chosen_folder_saves_nothing(tmp_path, monkeypatch, capsys):
    import sync.stage_folder as stage_folder_module

    monkeypatch.setattr(stage_folder_module, "_ask_yes_no", lambda *_args: True)
    monkeypatch.setattr(stage_folder_module, "pick_folder", lambda *_args, **_kwargs: "")

    stage_folder_module.prompt_save_to_stage_folder(str(_fake_project(tmp_path)))

    assert "Папку не обрано - resources та output нікуди не збережено." in capsys.readouterr().out


def test_prompt_save_to_stage_folder_copies_into_the_chosen_folder(tmp_path, monkeypatch, capsys):
    """"Перезаписати наявний етап?" - Ні: як і раніше, новий етап з наступним номером."""
    import sync.stage_folder as stage_folder_module

    destination = tmp_path / "листопад"
    (destination / "1 етап").mkdir(parents=True)
    monkeypatch.setattr(stage_folder_module, "_ask_yes_no", _answers({"Зберегти": True, "Перезаписати": False}))
    monkeypatch.setattr(stage_folder_module, "pick_folder", lambda *_args, **_kwargs: str(destination))

    stage_folder_module.prompt_save_to_stage_folder(str(_fake_project(tmp_path)))

    assert (destination / "2 етап" / "resources" / "ОБЛІК.xlsx").exists()
    assert (destination / "2 етап" / "output" / "br").is_dir()
    assert os.listdir(destination / "1 етап") == []
    assert f"resources та output збережено в {destination / '2 етап'}." in capsys.readouterr().out


def _answers(by_question_start):
    """_ask_yes_no, що відповідає за початком питання."""
    def ask(message, _default):
        return next(answer for start, answer in by_question_start.items() if message.startswith(start))
    return ask


class _FakeStageList:
    """ListPrompt "Оберіть етап, який перезаписати:" - обирає choose(choices)."""
    shown = []

    def __init__(self, message, choices, default):
        self.choices, self.default = choices, default
        _FakeStageList.shown.append(self)

    def execute(self):
        return _FakeStageList.choose(self.choices)


def _stage_with_old_files(stage):
    (stage / "resources").mkdir(parents=True)
    (stage / "resources" / "старий.xlsx").write_bytes(b"old")
    (stage / "output").mkdir()
    (stage / "output" / "старий.docx").write_bytes(b"old")
    (stage / "нотатки.txt").write_text("моє", encoding="utf-8")


def test_overwrite_stage_replaces_resources_and_output_and_keeps_other_files(tmp_path):
    import sync.stage_folder as stage_folder_module

    project_dir = _fake_project(tmp_path)
    stage = tmp_path / "листопад" / "2 етап"
    _stage_with_old_files(stage)

    assert stage_folder_module.overwrite_stage(str(stage), str(project_dir)) == str(stage)

    assert sorted(os.listdir(stage)) == ["output", "resources", "нотатки.txt"]  # без тимчасових ".resources.нове"
    assert sorted(os.listdir(stage / "resources")) == ["changes", "НАЛАШТУВАННЯ.xlsx", "ОБЛІК.xlsx"]
    assert os.listdir(stage / "output") == ["br"]
    assert (stage / "нотатки.txt").read_text(encoding="utf-8") == "моє"


def test_overwrite_stage_with_an_open_file_leaves_the_stage_as_it_was(tmp_path, monkeypatch):
    """Windows не дає перейменувати теку з відкритим файлом (документ етапу
    відкрито в Word): етап лишається таким, як був, без тимчасових тек."""
    import sync.stage_folder as stage_folder_module

    project_dir = _fake_project(tmp_path)
    stage = tmp_path / "листопад" / "2 етап"
    _stage_with_old_files(stage)
    real_rename = os.rename

    def rename(source, target):
        if os.path.normpath(source) == os.path.normpath(stage / "output"):
            raise PermissionError("файл відкрито в Word")
        return real_rename(source, target)

    monkeypatch.setattr(stage_folder_module.os, "rename", rename)

    monkeypatch.setattr(stage_folder_module, "_busy_files", lambda folder: ["старий.docx"] if folder.endswith("output") else [])

    with pytest.raises(OSError, match="відкрито: «старий.docx». Збережіть і закрийте"):
        stage_folder_module.overwrite_stage(str(stage), str(project_dir))

    assert sorted(os.listdir(stage)) == ["output", "resources", "нотатки.txt"]
    assert os.listdir(stage / "resources") == ["старий.xlsx"]
    assert os.listdir(stage / "output") == ["старий.docx"]


def test_busy_files_names_the_file_held_by_another_program(tmp_path):
    import win32con
    import win32file
    import sync.stage_folder as stage_folder_module

    (tmp_path / "br").mkdir()
    (tmp_path / "br" / "вільний.docx").write_bytes(b"x")
    held = tmp_path / "br" / "відкритий.docx"
    held.write_bytes(b"x")
    handle = win32file.CreateFile(str(held), win32con.GENERIC_READ, 0, None, win32con.OPEN_EXISTING, 0, None)
    try:
        assert stage_folder_module._busy_files(str(tmp_path)) == ["відкритий.docx"]
        assert "«відкритий.docx»" in stage_folder_module._busy_explanation("1 етап", [str(tmp_path)])
    finally:
        handle.Close()
    assert stage_folder_module._busy_files(str(tmp_path)) == []


@pytest.mark.parametrize("visible, other_open, quits", [(False, False, True), (True, False, False), (False, True, False)])
def test_overwrite_stage_closes_its_documents_left_in_word(tmp_path, monkeypatch, visible, other_open, quits):
    """Регресія: документ етапу тримав прихований Word - користувач його не бачив
    і не міг закрити, а етап не перезаписувався. Документ із незбереженими
    правками й документи поза етапом лишаються відкритими."""
    import pythoncom
    import win32com.client
    import sync.stage_folder as stage_folder_module

    stage = tmp_path / "грудень" / "1 етап"
    _stage_with_old_files(stage)

    class Word:
        Visible = visible
        Documents = []
        quit = False

        def Quit(self):
            self.quit = True

    word = Word()

    class Doc:
        def __init__(self, path, saved):
            self.FullName, self.Saved = str(path), saved

        def Close(self, SaveChanges=None):
            word.Documents.remove(self)

    word.Documents = [Doc(stage / "output" / "старий.docx", True)]
    left = [Doc(stage / "output" / "з правками.docx", False), Doc(tmp_path / "чужий.docx", True)] if other_open else []
    word.Documents += left
    monkeypatch.setattr(pythoncom, "CoInitialize", lambda: None)
    monkeypatch.setattr(pythoncom, "CoUninitialize", lambda: None)
    monkeypatch.setattr(win32com.client, "GetActiveObject", lambda name: word)

    assert stage_folder_module.overwrite_stage(str(stage), str(_fake_project(tmp_path))) == str(stage)
    assert word.Documents == left
    assert word.quit is quits


def test_prompt_overwrites_the_stage_chosen_from_the_list(tmp_path, monkeypatch, capsys):
    """"Перезаписати наявний етап?" - Так: список етапів обраної папки (найновіший
    за замовчуванням), обраний етап перезаписується, новий не створюється."""
    import sync.stage_folder as stage_folder_module

    destination = tmp_path / "листопад"
    _stage_with_old_files(destination / "1 етап")
    (destination / "2 етап").mkdir()
    _FakeStageList.shown = []
    _FakeStageList.choose = staticmethod(lambda choices: next(c["value"] for c in choices if c["name"] == "1 етап"))
    monkeypatch.setattr(stage_folder_module, "ListPrompt", _FakeStageList)
    monkeypatch.setattr(stage_folder_module, "_ask_yes_no", _answers({"Зберегти": True, "Перезаписати": True}))
    monkeypatch.setattr(stage_folder_module, "pick_folder", lambda *_args, **_kwargs: str(destination))

    stage_folder_module.prompt_save_to_stage_folder(str(_fake_project(tmp_path)))

    shown = _FakeStageList.shown[0]
    assert [choice["name"] for choice in shown.choices] == ["2 етап", "1 етап"]
    assert shown.default == str(destination / "2 етап")
    assert sorted(os.listdir(destination)) == ["1 етап", "2 етап"]
    assert sorted(os.listdir(destination / "1 етап" / "resources")) == ["changes", "НАЛАШТУВАННЯ.xlsx", "ОБЛІК.xlsx"]
    assert os.listdir(destination / "2 етап") == []
    assert f"Етап {destination / '1 етап'} перезаписано поточними resources та output." in capsys.readouterr().out


def test_prompt_overwrite_of_a_picked_stage_folder_offers_it_first(tmp_path, monkeypatch):
    """Обрано саму папку етапу - у списку її сусіди, вона за замовчуванням."""
    import sync.stage_folder as stage_folder_module

    destination = tmp_path / "листопад"
    for name in ("1 етап", "2 етап"):
        (destination / name).mkdir(parents=True)
    _FakeStageList.shown = []
    _FakeStageList.choose = staticmethod(lambda _choices: None)
    monkeypatch.setattr(stage_folder_module, "ListPrompt", _FakeStageList)
    monkeypatch.setattr(stage_folder_module, "_ask_yes_no", _answers({"Зберегти": True, "Перезаписати": True}))
    monkeypatch.setattr(stage_folder_module, "pick_folder", lambda *_args, **_kwargs: str(destination / "1 етап"))

    stage_folder_module.prompt_save_to_stage_folder(str(_fake_project(tmp_path)))

    assert _FakeStageList.shown[0].default == str(destination / "1 етап")
    assert sorted(os.listdir(destination)) == ["1 етап", "2 етап"]  # етап не обрано - нічого не змінено


def test_prompt_without_stages_does_not_ask_to_overwrite(tmp_path, monkeypatch):
    """В обраній папці етапів ще немає - перезаписувати нічого: питання
    "Перезаписати наявний етап?" не ставиться, одразу створюється "1 етап"."""
    import sync.stage_folder as stage_folder_module

    destination = tmp_path / "листопад"
    destination.mkdir()
    asked = []

    def ask(message, _default):
        asked.append(message)
        return True

    monkeypatch.setattr(stage_folder_module, "_ask_yes_no", ask)
    monkeypatch.setattr(stage_folder_module, "pick_folder", lambda *_args, **_kwargs: str(destination))

    stage_folder_module.prompt_save_to_stage_folder(str(_fake_project(tmp_path)))

    assert asked == ["Зберегти resources та output в іншій папці?"]
    assert (destination / "1 етап" / "resources" / "ОБЛІК.xlsx").exists()


def test_prompt_steps_go_in_the_order_the_user_asked_for(tmp_path, monkeypatch):
    """1) Зберегти? Так 2) папка 3) Перезаписати етап? Так 4) вибір етапу 5) перезапис."""
    import sync.stage_folder as stage_folder_module

    destination = tmp_path / "листопад"
    _stage_with_old_files(destination / "1 етап")
    steps = []

    def ask(message, _default):
        steps.append(message)
        return True

    def pick(*_args, **_kwargs):
        steps.append("папка")
        return str(destination)

    real_overwrite = stage_folder_module.overwrite_stage

    def overwrite(stage_dir, project_dir):
        steps.append("перезапис")
        return real_overwrite(stage_dir, project_dir)

    _FakeStageList.shown = []
    _FakeStageList.choose = staticmethod(lambda choices: steps.append("вибір етапу") or choices[0]["value"])
    monkeypatch.setattr(stage_folder_module, "ListPrompt", _FakeStageList)
    monkeypatch.setattr(stage_folder_module, "_ask_yes_no", ask)
    monkeypatch.setattr(stage_folder_module, "pick_folder", pick)
    monkeypatch.setattr(stage_folder_module, "overwrite_stage", overwrite)

    stage_folder_module.prompt_save_to_stage_folder(str(_fake_project(tmp_path)))

    assert steps == [
        "Зберегти resources та output в іншій папці?", "папка", "Перезаписати наявний етап?", "вибір етапу", "перезапис",
    ]
    assert sorted(os.listdir(destination / "1 етап" / "resources")) == ["changes", "НАЛАШТУВАННЯ.xlsx", "ОБЛІК.xlsx"]


def test_constants_month_uses_current_month_when_interactive_prompts_skipped(monkeypatch):
    """SKIP_CONSTANTS_INTERACTIVE_PROMPTS=1 (index.py виставляє це ДО імпорту
    для деяких режимів - run_mode_prompt.MODES_WITHOUT_CONSTANTS_PROMPTS,
    напр. "Перевірка рапорту та ЖБД", де питання місяця геть не по темі) -
    MONTH береться напряму з поточної дати, без InquirerPy-запиту. Той самий
    ізольований спосіб завантаження модуля, що й
    test_constants_always_uses_project_resources_and_output вище - жодного
    InquirerPy-виклику тут не відбувається взагалі, монкіпатчити нема чого)."""
    import importlib.util
    from datetime import datetime as dt

    monkeypatch.setenv("SKIP_CONSTANTS_INTERACTIVE_PROMPTS", "1")

    constants_path = str(Path(__file__).resolve().parent.parent / "constants.py")
    spec = importlib.util.spec_from_file_location("generator_br_and_report_for_money_constants_for_skip_test", constants_path)
    br_constants = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(br_constants)

    assert br_constants.MONTH == dt.now().strftime("%m")
