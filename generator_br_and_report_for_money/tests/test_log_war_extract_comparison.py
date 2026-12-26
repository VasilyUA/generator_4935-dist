import os
import sys
from datetime import datetime
from pathlib import Path

from docx import Document

sys.path.append(str(Path(__file__).resolve().parent.parent))

from checker_log_war import compare_extracts, launcher
from checker_log_war.extract_comparison import (
    ABSENT, CHANGED, DIFFERENT, EXTRA, MISSING, MOVED, SAME, compare, compare_day, read_extracts, scan_log_war_folder,
    split_points,
)
from checker_log_war.text_changes import ADD, REMOVE, SIGNS, TEXT, context_sides

# Вигадані підрозділи, позиції й люди - справжніх назв і ПІБ у тестах немає.
POINT_4 = ("На виконання бойового розпорядження командира бригади №100 від 01.11.2026 продовжити ведення "
           "стійкої позиційної оборони.")
LINE_1 = ("1 рота з метою утримання РОП «ПЕРША» здійснювати оборону визначених позицій, до складу залучити: "
          "солдат ПЕРШИЙ Перший Першович, солдат ДРУГИЙ Другий Другович;")
LINE_2 = "2 рота забезпечити готовність резервів до негайного реагування, до складу залучити: солдат ТРЕТІЙ Третій Третьович;"
LINE_6 = ("1 рота з метою утримання РОП «ПЕРША» здійснювала оборону визначених позицій, до складу були залучені: "
          "солдат ПЕРШИЙ Перший Першович;")


def _extract(folder, date, lines4=(POINT_4,), lines5=(LINE_1, LINE_2), lines6=(LINE_6,), number="10", kind="ЩОДЕННА"):
    """Витяг з ЖБД як у генераторі: таблиця, у другому рядку - дата й текст пунктів.
    number="" - номера БР ще немає, None - файл названо без "№"."""
    doc = Document()
    table = doc.add_table(rows=2, cols=2)
    table.cell(0, 0).text, table.cell(0, 1).text = "Дата, час", "Завдання військ та стисле висвітлення ходу бойових дій"
    table.cell(1, 0).text = date
    cell = table.cell(1, 1)
    lines = ["...", "4. Коротке викладення отриманого бойового завдання.", *lines4, "...",
             "5. Рішення командира (бат) військової частини.", f"На виконання БР №{number or ''} від {date}, здійснити:",
             *lines5, "...", "6. Відомості про виконання бойового завдання.", *lines6]
    cell.paragraphs[0].text = lines[0]
    for line in lines[1:]:
        cell.add_paragraph(line)
    name = f"Витяг з ЖБД для БР - {'' if number is None else f'№{number} '}{date} {kind}.docx"
    doc.save(os.path.join(folder, name))
    return name


def _log_war(folder, date, section4=None, section5=None, section6=None, name=None):
    """ЖБД як у користувача: таблиця, увесь текст - в одній клітинці."""
    section4 = [f"Протягом {date} року від командира бригади було отримано :", POINT_4] if section4 is None else section4
    section5 = ["Бр командира бат:", f"На виконання БР №10 від {date}, здійснити:", LINE_1, LINE_2] if section5 is None else section5
    section6 = ["Хід виконання спланованих завдань:", LINE_6] if section6 is None else section6
    lines = ["Загальна обстановка", "2. Бойовий склад.", "3. Відомості про противника.",
             "4. Коротке викладення отриманого бойового завдання.", *section4,
             "5. Рішення командира військової частини (бат) та бойові завдання.", *section5,
             "5.1 Відправленні телеграми та позатермінові бойові донесення.", "Немає.",
             "6. Відомості про виконання бойового завдання.", *section6,
             "6.1 Хід ведення бойових дій.", "6.1.1. Противник 0 разів проводив штурмові дії:",
             "8. Дані про захоплення полонених та трофеї", "9. Втрати своїх військ"]
    doc = Document()
    table = doc.add_table(rows=1, cols=3)
    table.cell(0, 0).text = date
    cell = table.cell(0, 1)
    cell.paragraphs[0].text = lines[0]
    for line in lines[1:]:
        cell.add_paragraph(line)
    path = os.path.join(folder, name or f"ЖБД {date}.docx")
    doc.save(path)
    return path


def _day(tmp_path, **log_war):
    extracts_dir, log_war_dir = tmp_path / "logwar", tmp_path / "ЖБД"
    extracts_dir.mkdir(exist_ok=True)
    log_war_dir.mkdir(exist_ok=True)
    extract_kwargs = log_war.pop("extract", {})
    _extract(str(extracts_dir), "02.11.2026", **extract_kwargs)
    path = _log_war(str(log_war_dir), "02.11.2026", **log_war)
    return compare_day(read_extracts(str(extracts_dir)), path)


def _states(day):
    return {result.point: result.state for result in day.points}


def _replaced(change):
    """(що замінити, на що) зміни слів - без сусідніх слів."""
    return tuple("".join(text for text, changed in side if changed) for side in context_sides([(change.old, change.new)], 0))


ORDER_LINE = "На виконання БР №10 від 02.11.2026, здійснити:"


def test_same_text_with_other_quotes_and_spaces_has_no_findings(tmp_path):
    """Лапки «» і "", апостроф, тире, нерозривні й подвійні пробіли - не різниця."""
    line_1 = LINE_1.replace("«ПЕРША»", '"ПЕРША"').replace(" здійснювати", "  здійснювати")
    day = _day(tmp_path, section5=["Бр командира бат:", ORDER_LINE, line_1, LINE_2.replace(" до ", "\u00a0до ")])
    assert _states(day) == {4: SAME, 5: SAME, 6: SAME}
    assert day.same and day.findings == []


def test_changed_word_is_reported(tmp_path):
    day = _day(tmp_path, section5=[ORDER_LINE, LINE_1.replace("«ПЕРША»", "«ДРУГА»"), LINE_2])
    assert _states(day) == {4: SAME, 5: DIFFERENT, 6: SAME}
    [finding] = day.findings
    assert (finding.kind, finding.point, finding.small) == (CHANGED, 5, False)
    assert finding.extract_text == LINE_1   # з лапками «», як у файлі
    assert finding.jbd_text.startswith("1 рота з метою утримання РОП «ДРУГА»")
    [change] = finding.changes
    assert (change.kind, _replaced(change)) == (TEXT, ("«ДРУГА»", "«ПЕРША»"))


def test_extra_names_in_log_war_are_to_remove(tmp_path):
    """Зайві прізвища в кінці абзацу ЖБД - теж різниця (прибрати)."""
    line_1 = LINE_1.replace("Другович;", "Другович, солдат ДЕСЯТИЙ Десятий Десятович;")
    [finding] = _day(tmp_path, section5=[ORDER_LINE, line_1, LINE_2]).findings
    [change] = finding.changes
    assert (change.kind, change.old, change.new) == (
        REMOVE, [("солдат ДЕСЯТИЙ Десятий Десятович", "солдат ДРУГИЙ Другий Другович")], [])


def test_paragraph_in_other_point_is_moved(tmp_path):
    """Текст пункту 4 користувач поставив у пункт 5."""
    day = _day(tmp_path, section4=["Протягом 02.11.2026 року від командира бригади було отримано :"],
               section5=["Бр командира бат:", POINT_4, ORDER_LINE, LINE_1, LINE_2])
    [finding] = day.findings
    assert (finding.kind, finding.point, finding.found_place) == (MOVED, 4, "5")


def test_missing_paragraph_says_after_which_to_add(tmp_path):
    [finding] = _day(tmp_path, section5=[ORDER_LINE, LINE_1]).findings
    assert (finding.kind, finding.point, finding.extract_text) == (MISSING, 5, LINE_2)
    assert finding.after == LINE_1


def test_point_without_the_text_is_absent_and_not_moved(tmp_path):
    """Тексту пункту 6 у ЖБД немає зовсім: схожий абзац пункту 5 - це пункт 5, а не
    "перенести в пункт 6", а рядок іншого БР - не змінений рядок цього."""
    day = _day(tmp_path, section4=["Протягом 02.11.2026 року від командира бригади було отримано :"],
               section6=["На виконання БР №11 від 02.11.2026, здійснити:", "3 рота прийняла поповнення."],
               extract={"lines6": (ORDER_LINE, LINE_6, LINE_2.replace("забезпечити", "забезпечувала"))})
    assert _states(day) == {4: ABSENT, 5: SAME, 6: ABSENT}
    assert day.findings == [] and not day.same


def test_order_line_with_other_number_is_changed_only_before_its_text(tmp_path):
    day = _day(tmp_path, section5=["На виконання БР №77 від 02.11.2026, здійснити:", "3 рота прийняти поповнення.",
                                   "На виконання БР №11 від 02.11.2026, здійснити:", LINE_1, LINE_2])
    [finding] = day.findings
    assert [_replaced(change) for change in finding.changes] == [("№11", "№10")]


def test_number_unknown_in_the_extract_is_not_a_difference(tmp_path):
    """"№ від 02.11.2026" - номера БР у витязі ще немає, а в ЖБД його вже вписали."""
    day = _day(tmp_path, extract={"number": ""})
    assert day.extracts[0].label == "ЩОДЕННА"
    assert day.same


def test_log_war_paragraph_is_matched_with_one_extract_paragraph(tmp_path):
    """Два схожі абзаци витягу, а в ЖБД такий один, ще й змінений: другого бракує."""
    other = LINE_1.replace("1 рота", "3 рота")
    day = _day(tmp_path, extract={"lines5": (other, LINE_1, LINE_2)},
               section5=[ORDER_LINE, LINE_1.replace("«ПЕРША»", "«ДРУГА»"), LINE_2])
    assert [(finding.kind, finding.extract_text) for finding in day.findings] == [(MISSING, other), (CHANGED, LINE_1)]


def test_extra_log_war_paragraphs_are_reported_once(tmp_path):
    """Зайвий абзац серед тексту витягу і такі самі одразу після нього; решта ЖБД
    (інші розпорядження, готовність) - не про цей витяг."""
    named = [f"{name}. Продовжити оборону позицій {name} до окремого розпорядження командира батальйону."
             for name in ("АБ", "ВГ", "ДЕ", "ЖЗ")]
    extracts_dir = tmp_path / "logwar"
    extracts_dir.mkdir()
    _extract(str(extracts_dir), "02.11.2026", lines5=(named[0], named[2]), kind="ЗАВДАННЯ")
    day = _day(tmp_path, extract={"lines5": (named[0], named[2])},
               section5=["Бр командира бат:", ORDER_LINE, *named, "Готовність до виконання завдань - негайно."])
    assert len(day.extracts) == 2
    assert [(finding.kind, finding.jbd_text) for finding in day.findings] == [(EXTRA, named[1]), (EXTRA, named[3])]


def test_only_signs_differ_is_small(tmp_path):
    [finding] = _day(tmp_path, section5=[ORDER_LINE, LINE_1.replace("Першович,", "Першович;"), LINE_2]).findings
    assert finding.small
    assert [change.kind for change in finding.changes] == [SIGNS]


def test_same_paragraph_of_two_extracts_is_one_finding(tmp_path):
    extracts_dir, log_war_dir = tmp_path / "logwar", tmp_path / "ЖБД"
    extracts_dir.mkdir()
    log_war_dir.mkdir()
    for number, kind in (("10", "ЩОДЕННА"), ("11", "ЗАВДАННЯ")):
        _extract(str(extracts_dir), "02.11.2026", number=number, kind=kind)
    path = _log_war(str(log_war_dir), "02.11.2026", section4=[POINT_4.replace("№100", "№101")])
    day = compare_day(read_extracts(str(extracts_dir)), path)
    assert [result.state for result in day.points if result.point == 4] == [DIFFERENT, DIFFERENT]
    assert [finding.point for finding in day.findings if finding.point == 4] == [4]


def test_numbered_list_inside_point_6_is_not_a_heading(tmp_path):
    names = [f"{number}. солдат ВИГАДАНИЙ Вигаданий Вигаданович" for number in range(1, 9)]
    assert _day(tmp_path, section6=["Протягом поточної доби було виконано:", *names,
                                    "Хід виконання спланованих завдань:", LINE_6]).same


def test_merged_paragraphs_keep_the_other_paragraph_out_of_the_change(tmp_path):
    """Два абзаци витягу в ЖБД злились в один: зміна лише своя, без тексту сусіда."""
    merged = LINE_1.replace("«ПЕРША»", "«ДРУГА»") + " " + LINE_2
    [finding] = _day(tmp_path, section5=[ORDER_LINE, merged]).findings
    assert [_replaced(change) for change in finding.changes] == [("«ДРУГА»", "«ПЕРША»")]
    assert finding.jbd_text == LINE_1.replace("«ПЕРША»", "«ДРУГА»")


def test_split_paragraph_is_still_the_same_paragraph(tmp_path):
    """Абзац витягу в ЖБД розірвався на два, та ще й зі зміною."""
    first, second = LINE_1.replace("«ПЕРША»", "«ДРУГА»").split(", до складу ")
    [finding] = _day(tmp_path, section5=[ORDER_LINE, first + ",", "до складу " + second, LINE_2]).findings
    assert [_replaced(change) for change in finding.changes] == [("«ДРУГА»", "«ПЕРША»")]


def test_people_written_in_a_column_are_the_list_of_their_paragraph(tmp_path):
    """У ЖБД кожна людина з нового рядка, у витязі всі в одному абзаці - це той самий список."""
    text, people = LINE_1.split("залучити: ")
    first, second = people.split(", ")
    assert _day(tmp_path, section5=[ORDER_LINE, text + "залучити:", first + ",", "", second, LINE_2]).same

    column = [text + "залучити:", first + ",", "солдат ДЕСЯТИЙ Десятий Десятович,"]
    [finding] = _day(tmp_path, section5=[ORDER_LINE, *column, LINE_2]).findings
    assert (finding.kind, finding.extract_text) == (CHANGED, LINE_1)
    assert {change.kind: change.old or change.new for change in finding.changes if change.kind in (REMOVE, ADD)} == {
        REMOVE: [("солдат ДЕСЯТИЙ Десятий Десятович", first)], ADD: [("солдат ДРУГИЙ Другий Другович", first)]}


def test_person_torn_from_the_rank_by_a_line_break_is_the_same_person(tmp_path):
    torn = LINE_1.replace("солдат ДРУГИЙ", "солдат\nДРУГИЙ")
    assert _day(tmp_path, section5=[ORDER_LINE, torn, LINE_2]).same


def test_people_after_a_heading_are_not_part_of_it():
    document = split_points(["6. Пункт шість.", "солдат ПЕРШИЙ Перший Першович", "солдат ДРУГИЙ Другий Другович", "текст"])
    assert [p.text for p in document.points[6]] == ["солдат ПЕРШИЙ Перший Першович солдат ДРУГИЙ Другий Другович", "текст"]
    assert document.headings == {6: "6. Пункт шість."}


def test_soft_line_breaks_are_separate_paragraphs(tmp_path):
    assert _day(tmp_path, section5=[ORDER_LINE + "\n" + LINE_1 + "\n" + LINE_2]).same


def test_split_points_stops_at_subpoint_and_keeps_places():
    document = split_points(["4. Пункт чотири.", "текст 4", "5. Пункт п'ять.", "текст 5", "5.1 Телеграми.", "телеграма",
                             "6. Пункт шість.", "1. солдат ПЕРШИЙ", "2. солдат ДРУГИЙ", "текст 6", "6.1 Хід бою.",
                             "13.11.2026 дата - не заголовок", "8. Трофеї"])
    assert [p.text for p in document.points[5]] == ["текст 5"]
    assert [p.text for p in document.points[6]] == ["1. солдат ПЕРШИЙ", "2. солдат ДРУГИЙ", "текст 6"]
    assert sorted(document.headings) == [4, 5, 6, 8]
    assert next(p.place for p in document.paragraphs if p.text == "телеграма") == "5.1"


def test_scan_skips_template_lock_and_old_word_files(tmp_path):
    for name in ("ЖБД 01.11.2026.docx", "шаблон ЖБД 02.11.2026.docx", "~$Д 03.11.2026.docx", "ЖБД 04.11.2026.doc",
                 "~WRL0001.tmp"):
        (tmp_path / name).write_bytes(b"")
    (tmp_path / "підтека").mkdir()
    (tmp_path / "підтека" / "ЖБД 05.11.2026.docx").write_bytes(b"")
    assert sorted(scan_log_war_folder(str(tmp_path))) == [datetime(2026, 11, 1), datetime(2026, 11, 5)]


def test_read_extracts_parses_names_with_and_without_number(tmp_path):
    """"№ 02.11.2026" - так називається файл, поки номера БР немає."""
    _extract(str(tmp_path), "02.11.2026", number="10", kind="ЩОДЕННА")
    _extract(str(tmp_path), "02.11.2026", number="", kind="ЗАВДАННЯ")
    _extract(str(tmp_path), "03.11.2026", number=None, kind="ВХІД ВИХІД")
    (tmp_path / "Різниця з ЖБД (Листопад).docx").write_bytes(b"")
    extracts = read_extracts(str(tmp_path))
    assert sorted(extract.label for extract in extracts) == ["ВХІД ВИХІД", "ЗАВДАННЯ", "№10 ЩОДЕННА"]
    assert extracts[0].points[5][1] == LINE_1


def test_days_without_log_war_are_listed(tmp_path):
    extracts_dir, log_war_dir = tmp_path / "logwar", tmp_path / "ЖБД"
    extracts_dir.mkdir()
    log_war_dir.mkdir()
    _extract(str(extracts_dir), "02.11.2026")
    _extract(str(extracts_dir), "03.11.2026", number="11")
    _log_war(str(log_war_dir), "02.11.2026")
    comparison = compare(read_extracts(str(extracts_dir)), str(log_war_dir))
    assert [day.date for day in comparison.days] == [datetime(2026, 11, 2)]
    assert [date for date, _extracts in comparison.without_log_war] == [datetime(2026, 11, 3)]


def test_folder_choice_puts_folder_with_extract_dates_first(tmp_path):
    resources = tmp_path / "resources"
    for folder, day in (("Жовтень", "10.10.2026"), ("Листопад", "02.11.2026")):
        (resources / folder).mkdir(parents=True)
        (resources / folder / f"ЖБД {day}.docx").write_bytes(b"")
    (resources / "інше").mkdir()
    seen = []

    def first(choices):
        seen.extend(choice["name"] for choice in choices)
        return choices[0]["value"]

    path = compare_extracts.choose_log_war_folder([datetime(2026, 11, 2)], str(resources), ask=first)
    assert os.path.basename(path) == "Листопад"
    assert [name.split("  ")[0] for name in seen] == ["Листопад", "Жовтень", "Інша папка...", "Вихід"]
    assert compare_extracts.choose_log_war_folder([], str(resources), ask=lambda choices: compare_extracts._EXIT) == ""
    picked = compare_extracts.choose_log_war_folder([], str(resources), ask=lambda choices: compare_extracts._OTHER,
                                                    pick=lambda title, start: "C:/інша")
    assert picked == "C:/інша"


def test_resources_next_to_the_extracts_are_used_where_there_is_no_program(tmp_path):
    """На іншому комп'ютері є лише папка етапу (resources і output) - ЖБД з неї;
    на комп'ютері з програмою - як і раніше, resources програми."""
    program, stage = tmp_path / "program" / "resources", tmp_path / "етап"
    extracts_dir = stage / "output" / "logwar"
    extracts_dir.mkdir(parents=True)
    nearby = stage / "resources"
    choose = lambda: compare_extracts.resources_folder(str(extracts_dir), str(program))

    assert choose() == str(nearby)  # немає ні програми, ні ЖБД
    (nearby / "Листопад").mkdir(parents=True)
    (nearby / "Листопад" / "ЖБД 02.11.2026.docx").write_bytes(b"")
    assert choose() == str(nearby)
    program.mkdir(parents=True)
    assert choose() == str(nearby)  # програма є, а ЖБД лише в етапі
    (program / "Листопад").mkdir()
    (program / "Листопад" / "ЖБД 02.11.2026.docx").write_bytes(b"")
    assert choose() == str(program)


def test_folder_choice_lists_folders_in_prompt(tmp_path, monkeypatch):
    resources = tmp_path / "resources"
    (resources / "Листопад МП 2026").mkdir(parents=True)
    for day in ("01.11.2026", "30.11.2026"):
        (resources / "Листопад МП 2026" / f"ЖБД {day}.docx").write_bytes(b"")
    captured = {}

    class FakePrompt:
        def __init__(self, message, choices, default):
            captured.update(message=message, choices=choices, default=default)

        def execute(self):
            return captured["choices"][0]["value"]

    monkeypatch.setattr(compare_extracts, "ListPrompt", FakePrompt)
    path = compare_extracts.choose_log_war_folder([datetime(2026, 11, 1)], str(resources))
    assert captured["message"] == "Оберіть папку ЖБД:"
    assert [choice["name"] for choice in captured["choices"]] == [
        "Листопад МП 2026  (2 файли ЖБД, 01.11-30.11.2026)", "Інша папка...", "Вихід"]
    assert path.endswith("Листопад МП 2026")


def test_run_writes_report_next_to_extracts(tmp_path):
    extracts_dir, log_war_dir = tmp_path / "logwar", tmp_path / "Листопад"
    extracts_dir.mkdir()
    log_war_dir.mkdir()
    _extract(str(extracts_dir), "02.11.2026")
    _log_war(str(log_war_dir), "02.11.2026", section5=["На виконання БР №10 від 02.11.2026, здійснити:", LINE_1])
    path = compare_extracts.run(str(extracts_dir), str(log_war_dir), open_report=False)
    assert path == str(extracts_dir / "Різниця з ЖБД (Листопад).docx")
    texts = [cell.text for table in Document(path).tables for row in table.rows for cell in row.cells]
    assert "цього абзацу немає" in texts and "відрізняється 1 з 3 абзаців" in texts
    assert compare_extracts.run(str(tmp_path / "немає"), str(log_war_dir), open_report=False) == ""
    # Чи є в resources користувача теки ЖБД, тест не знає: немає - замість списку відкрилось би вікно.
    assert compare_extracts.run(str(extracts_dir), None, open_report=False, ask=lambda choices: compare_extracts._EXIT,
                                pick=lambda title, start: "") == ""


def test_launcher_is_ascii_and_runs_the_comparison(tmp_path, monkeypatch):
    monkeypatch.setattr(launcher, "write_portable", lambda folder: None)
    text = launcher.launcher_text("C:\\generator\\generator_br_and_report_for_money")
    assert text.isascii()
    assert "\r\n" in text
    assert '"%PY%" -m checker_log_war.compare_extracts "%~dp0."' in text
    assert 'set "PROJECT=%~dp0..\\.."' in text
    assert 'set "PROJECT=C:\\generator\\generator_br_and_report_for_money"' in text
    assert "venv\\Scripts\\python.exe" in text and text.rstrip().endswith("pause")
    assert "set \"PROJECT=C:" not in launcher.launcher_text("C:\\Користувач\\generator_br_and_report_for_money")

    assert launcher.write_launcher(str(tmp_path)) == ""
    _extract(str(tmp_path), "02.11.2026")
    path = launcher.write_launcher(str(tmp_path))
    assert os.path.basename(path) == "Порівняти з ЖБД.bat"
    assert open(path, "rb").read().decode("ascii") == launcher.launcher_text()
