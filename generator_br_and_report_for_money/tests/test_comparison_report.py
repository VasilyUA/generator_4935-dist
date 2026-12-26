import sys
from datetime import datetime
from pathlib import Path

import pytest
from docx import Document
from docx.oxml.ns import qn

sys.path.append(str(Path(__file__).resolve().parent.parent))

from checker_log_war import comparison_report
from checker_log_war.comparison_rows import paragraph_names, plural
from checker_log_war.extract_comparison import compare, read_extracts
from test_log_war_extract_comparison import LINE_1, LINE_2, LINE_6, POINT_4, _extract, _log_war

HEADINGS = ["Зараз у ЖБД", "Має бути, як у витязі"]


def _order_line(date, number="10"):
    return f"На виконання БР №{number} від {date}, здійснити:"


@pytest.fixture
def folders(tmp_path):
    folders = tmp_path / "logwar", tmp_path / "Листопад МП 2026"
    for folder in folders:
        folder.mkdir()
    return folders


def _report(folders):
    extracts_dir, log_war_dir = map(str, folders)
    comparison = compare(read_extracts(extracts_dir), log_war_dir)
    path = comparison_report.write_report(comparison, str(folders[0] / "звіт.docx"), datetime(2026, 12, 25, 10, 0))
    return Document(path)


def _rows(table):
    return [[cell.text.replace("\u00a0", " ") for cell in row.cells] for row in table.rows]


def _day_tables(doc):
    return [_rows(table)[1:] for table in doc.tables if _rows(table)[0][1:] == HEADINGS]


def _texts(doc):
    texts = [paragraph.text for paragraph in doc.paragraphs]
    return "\n".join(texts + [text for table in doc.tables for row in _rows(table) for text in row])


def _headings(doc):
    return [paragraph.text for paragraph in doc.paragraphs if paragraph.style.name == "Heading 2"]


def _marked(cell):
    """Підсвічені слова клітинки."""
    return [run.text for paragraph in cell.paragraphs for run in paragraph.runs if run._r.find(f".//{qn('w:shd')}") is not None]


def test_table_says_where_and_what_to_replace_with_what(folders):
    _extract(str(folders[0]), "02.11.2026")
    _log_war(str(folders[1]), "02.11.2026",
             section5=[_order_line("02.11.2026"), LINE_1.replace("«ПЕРША»", "«СТАРА»"),
                       LINE_2.replace("солдат ТРЕТІЙ", "матрос ТРЕТІЙ").replace(" до негайного", " негайного")])
    doc = _report(folders)

    assert [paragraph.text for paragraph in doc.paragraphs[:2]] == [
        "Різниця між ЖБД і витягами з ЖБД", "Листопад МП 2026, перевірено 25.12.2026 о 10:00"]
    assert _rows(doc.tables[0]) == [
        ["ЖБД", "Витяг", "Пункт 4", "Пункт 5", "Пункт 6"],
        ["02.11.2026", "№10 ЩОДЕННА", "збігається", "відрізняються 2 з 3 абзаців", "збігається"]]
    assert _headings(doc) == ["ЖБД 02.11.2026"]
    assert _day_tables(doc) == [[
        ["Пункт 5: 1 рота", "... з метою утримання РОП «СТАРА» здійснювати оборону визначених позицій ...",
         "... з метою утримання РОП «ПЕРША» здійснювати оборону визначених позицій ..."],
        ["Пункт 5: 2 рота", "... рота забезпечити готовність резервів негайного реагування, до складу ...  (дописати зелене)",
         "... рота забезпечити готовність резервів до негайного реагування, до складу ..."],
        ["Пункт 5: 2 рота\nінше звання", "матрос ТРЕТІЙ Третій Третьович", "солдат ТРЕТІЙ Третій Третьович"],
    ]]
    [_where, now, needed] = doc.tables[1].rows[1].cells
    assert (_marked(now), _marked(needed)) == (["«СТАРА»"], ["«ПЕРША»"])


def test_report_is_only_about_extracts_and_log_wars(folders):
    """Звірка порівнює два тексти - про книгу налаштувань і табель у звіті ні слова."""
    _extract(str(folders[0]), "02.11.2026")
    _extract(str(folders[0]), "03.11.2026", number="11")
    _log_war(str(folders[1]), "02.11.2026", section5=[_order_line("02.11.2026"), LINE_1], section6=["Нічого."])
    text = _texts(_report(folders)).upper()
    assert "ВИТЯГ" in text
    assert not any(word in text for word in ("НАЛАШТУВАН", "ОБЛІК", "ТАБЕЛЬ"))


def test_same_change_in_two_points_is_one_row(folders):
    new = "ВОП «НОВА» та ПВ «СВІЖА» обороняє"
    lines = [f"{name} разом із сусідами {new} до окремого розпорядження командира" for name in ("1 рота", "2 рота")]
    old = [line.replace(new, "ВОП «СТАРА» та ПВ «ДАВНЯ» обороняє") for line in lines]
    _extract(str(folders[0]), "02.11.2026", lines5=lines, lines6=(_order_line("01.11.2026", "9"), *lines))
    _log_war(str(folders[1]), "02.11.2026", section5=[_order_line("02.11.2026"), *old],
             section6=[_order_line("01.11.2026", "9"), *old])
    [[row]] = _day_tables(_report(folders))
    assert row[0] == "Пункти 5 і 6: 1 рота, 2 рота"


def test_days_with_the_same_changes_are_one_section(folders):
    for day in range(2, 7):
        date = f"0{day}.11.2026"
        _extract(str(folders[0]), date, number=str(day))
        line_2 = LINE_2.replace("ТРЕТІЙ", "ЧЕТВЕРТИЙ") if day == 5 else LINE_2
        _log_war(str(folders[1]), date, section5=[_order_line(date, str(day)), LINE_1.replace("«ПЕРША»", "«СТАРА»"), line_2])
    doc = _report(folders)
    assert _headings(doc) == ["ЖБД 02.11-04.11.2026 - у 3 файлах замінити те саме", "ЖБД 05.11.2026", "ЖБД 06.11.2026"]
    assert "Витяги №2 ЩОДЕННА, №3 ЩОДЕННА, №4 ЩОДЕННА. " in [paragraph.text for paragraph in doc.paragraphs]
    assert [len(rows) for rows in _day_tables(doc)] == [1, 3, 1]
    assert _day_tables(doc)[1][1:] == [
        ["Пункт 5: 2 рота", "солдат ЧЕТВЕРТИЙ Третій Третьович", "прибрати: у витязі цієї людини немає"],
        ["Пункт 5: 2 рота", "у списку цієї людини немає", "солдат ТРЕТІЙ Третій Третьович"]]
    # Дата у зведенні - посилання на розділ свого дня.
    links = [link.get(qn("w:anchor")) for link in doc.element.body.iter(qn("w:hyperlink"))]
    marks = [mark.get(qn("w:name")) for mark in doc.element.body.iter(qn("w:bookmarkStart"))]
    assert len(links) == 5 and set(links) == set(marks)


def test_absent_text_is_one_line_and_not_a_long_list(folders):
    """У ЖБД ще немає тексту витягу: рядок зведення, а не всі абзаци витягу підряд."""
    for day in ("02", "03", "04"):
        _extract(str(folders[0]), f"{day}.11.2026", number=str(int(day)))
        _log_war(str(folders[1]), f"{day}.11.2026", section4=["Протягом доби нічого."], section5=["Бр командира бат:"],
                 section6=["Хід виконання спланованих завдань:"] + ([LINE_6] if day == "04" else []))
    doc = _report(folders)
    absent = ["тексту немає"] * 3
    assert _rows(doc.tables[0])[1:] == [["02.11-03.11.2026", "усі витяги цих днів", *absent],
                                       ["04.11.2026", "№4 ЩОДЕННА", *absent[:2], "збігається"]]
    assert _headings(doc) == []
    assert LINE_1 not in _texts(doc)
    assert "відкрийте витяг за той самий день і скопіюйте" in _texts(doc)


def test_absent_point_and_missing_paragraphs_say_what_to_copy(folders):
    third = "3 рота утримувати рубіж, до складу залучити: солдат ДЕСЯТИЙ Десятий Десятович;"
    _extract(str(folders[0]), "02.11.2026", lines5=(LINE_1, LINE_2, third))
    _log_war(str(folders[1]), "02.11.2026", section4=["Протягом доби нічого."], section5=[_order_line("02.11.2026"), LINE_1])
    [[point_4, missing]] = _day_tables(_report(folders))
    assert point_4 == ["Пункт 4", "тексту з витягу немає", "скопіювати цей абзац з витягу №10 ЩОДЕННА"]
    assert missing[:2] == ["Пункт 5: 2 рота, 3 рота", "цих 2 абзаців немає"]
    assert missing[2].endswith("(скопіювати з витягу №10 ЩОДЕННА після абзацу «1 рота»)")


def test_letters_and_signs_are_short_rows_at_the_end(folders):
    _extract(str(folders[0]), "02.11.2026")
    _log_war(str(folders[1]), "02.11.2026",
             section5=[_order_line("02.11.2026"), LINE_1.replace("«ПЕРША»", "«Перша»").replace("Першович,", "Першович;"), LINE_2])
    doc = _report(folders)
    assert _rows(doc.tables[0])[1][2:] == ["збігається", "лише дрібне", "збігається"]
    assert _day_tables(doc) == [[["Пункт 5: 1 рота\nлише великі літери", "«Перша»", "«ПЕРША»"],
                                 ["Пункт 5: 1 рота\nлише розділові знаки", "Першович;", "Першович,"]]]


def test_mostly_changed_point_advises_to_replace_the_whole_text(folders):
    lines = [f"{number} рота продовжити оборону, знищувати противника вогнем та не допускати його просування"
             for number in range(1, 8)]
    changed = [line.replace("продовжити", "продовжувала").replace("знищувати", "знищувала").replace("допускати", "допускала")
               for line in lines]
    _extract(str(folders[0]), "02.11.2026", lines5=lines)
    _log_war(str(folders[1]), "02.11.2026", section5=[_order_line("02.11.2026"), *changed])
    doc = _report(folders)
    assert _rows(doc.tables[0])[1][3] == "відрізняються 7 з 8 абзаців"
    assert any("У пункті 5 відрізняються майже всі абзаци: простіше замінити їх" in paragraph.text for paragraph in doc.paragraphs)


def test_many_changes_of_one_paragraph_are_one_row(folders):
    words = [f"слово{number}" for number in range(40)]
    line = "1 рота " + " ".join(words)
    old = "1 рота " + " ".join(f"інше{number}" if number % 6 == 3 else word for number, word in enumerate(words))
    _extract(str(folders[0]), "02.11.2026", lines5=(line, LINE_2))
    _log_war(str(folders[1]), "02.11.2026", section5=[_order_line("02.11.2026"), old, LINE_2])
    doc = _report(folders)
    [[row]] = _day_tables(doc)
    assert row[0] == "Пункт 5: 1 рота\nзмінено в 7 місцях"
    assert _marked(doc.tables[1].rows[1].cells[2]) == [f"слово{number}" for number in range(3, 40, 6)]


def test_matching_files_have_no_differences(folders):
    _extract(str(folders[0]), "02.11.2026")
    _extract(str(folders[0]), "03.11.2026")
    _log_war(str(folders[1]), "02.11.2026")
    doc = _report(folders)
    text = _texts(doc)
    assert "Розбіжностей немає." in text
    assert "Немає файлів ЖБД за 03.11 - витяги за ці дні не порівняно." in text
    assert len(doc.tables) == 1 and len(doc.sections) == 1


def test_every_page_shows_the_day_and_page_number(folders):
    """Таблиця дня буває на кілька сторінок: день - у її шапці, яка повторюється на кожній."""
    for day in ("02", "03", "04"):
        _extract(str(folders[0]), f"{day}.11.2026")
        _log_war(str(folders[1]), f"{day}.11.2026", section4=[POINT_4.replace("№100", "№102" if day == "04" else "№101")])
    doc = _report(folders)
    tables = [table for table in doc.tables if _rows(table)[0][1:] == HEADINGS]
    assert [_rows(table)[0][0] for table in tables] == ["Де в ЖБД 02.11-03.11", "Де в ЖБД 04.11"]
    assert all(table.rows[0]._tr.find(f".//{qn('w:tblHeader')}") is not None for table in tables)

    summary, days = doc.sections
    width, height = days.page_width, days.page_height
    assert width and height and width > height
    assert summary.header.is_linked_to_previous and not days.header.is_linked_to_previous
    header = days.header.paragraphs[0]
    assert header.text.startswith("Різниця з ЖБД, Листопад МП 2026")
    assert [field.get(qn("w:instr")) for field in header._p.iter(qn("w:fldSimple"))] == ["PAGE"]


def test_unreadable_log_war_is_named(folders):
    _extract(str(folders[0]), "02.11.2026")
    (folders[1] / "ЖБД 02.11.2026.docx").write_bytes(b"not a word file")
    assert "Не вдалось прочитати ЖБД 02.11.2026.docx: це не документ Word (.docx) або файл пошкоджений." in _texts(_report(folders))


def test_paragraph_names_are_short():
    texts = ["На виконання бойового розпорядження командира бат №10 від 02.11.2026, здійснити:",
             "1 рота (4 од. техніки з екіпажами). Продовжити оборону", "мін. батр. у взаємодії з командирами підрозділів",
             "НШ-ЗКБ. Продовжити участь в обороні", "взв здійснювати розвідку", "Бронегрупа (2 од. техніки). Продовжити",
             "Управління силами бат та контроль за виконанням завдань", "Командиру 1 роти прийняти поповнення",
             "Командиру 1 роти підготувати позиції"]
    assert list(paragraph_names(texts).values()) == [
        "перший рядок", "1 рота", "мін. батр.", "НШ-ЗКБ", "взв", "Бронегрупа", "Управління силами бат...",
        "Командиру 1 роти прийняти поповнення", "Командиру 1 роти підготувати позиції"]


def test_dates_text_and_plural():
    dates = [datetime(2026, 11, day) for day in (1, 2, 3, 5, 7, 8)]
    assert comparison_report.dates_text(dates) == "01.11-03.11, 05.11, 07.11-08.11"
    assert [plural(n, "файл", "файли", "файлів") for n in (1, 3, 5, 11, 21, 22)] == \
        ["файл", "файли", "файлів", "файлів", "файл", "файли"]


def test_report_path_takes_next_name_when_file_is_busy(tmp_path, monkeypatch):
    first = tmp_path / "Різниця з ЖБД (Листопад МП 2026).docx"
    assert comparison_report.report_path(str(tmp_path), "resources/Листопад МП 2026") == str(first)
    first.write_bytes(b"")
    monkeypatch.setattr(comparison_report, "_writable", lambda path: False)
    assert comparison_report.report_path(str(tmp_path), "resources/Листопад МП 2026").endswith(
        "Різниця з ЖБД (Листопад МП 2026) (2).docx")
