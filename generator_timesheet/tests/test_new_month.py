"""Новий місяць (generators/new_month.py): ОБЛІК на наступний місяць, архів
минулого й чисті робочі теки. Прохання користувача 28.12.2026."""

import os
from datetime import date, datetime, timedelta
from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import PatternFill
from openpyxl.worksheet.filters import FilterColumn, Filters

import index
from content.oblik_timesheet import Timesheet
from generators import new_month as nm
from docx_fixtures import ARRIVAL_HEADER, DEPARTURE_HEADER, write_daily_report

_FIRST, _SECOND, _THIRD, _FOURTH = (
    "ПЕРШИЙ Перший Перший", "ДРУГИЙ Другий Другий", "ТРЕТІЙ Третій Третій", "ЧЕТВЕРТИЙ Четвертий Четвертий")


def _month_days(last_day):
    """Колонки ОБЛІК місяця last_day: останній день попереднього і весь місяць."""
    first = last_day.replace(day=1)
    return [first - timedelta(days=1) + timedelta(days=number) for number in range(last_day.day + 1)]


def _write_oblik(path, last_day, people):
    """people: {ПІБ: {день: статус}}; фільтр ховає другого, як після роботи в Excel."""
    days = _month_days(last_day)
    wb = Workbook()
    ws = wb.worksheets[0]
    ws.title = "Табель"
    ws.append(["ПІДРОЗДІЛ", "ПОСАДА", "ЗВАННЯ", "ПІБ", *(datetime(day.year, day.month, day.day) for day in days),
               "ПІДСТАВИ СПЕЦКОНТИНГЕНТУ"])
    for name, statuses in people.items():
        ws.append(["Альфа", "Стрілець", "матрос", name, *(statuses.get(day) for day in days), f"підстава {name}"])
    last = ws.cell(row=1, column=ws.max_column).column_letter
    ws.auto_filter.ref = f"A1:{last}{ws.max_row}"
    ws.auto_filter.filterColumn = [FilterColumn(colId=0, filters=Filters(filter=["Альфа"]))]
    ws.row_dimensions[3].hidden = True
    ws.conditional_formatting.add(f"E2:{last}{ws.max_row}", FormulaRule(formula=["FALSE"], fill=PatternFill()))
    wb.save(str(path))


class _Project:
    """Теки resources/output проєкту в tmp_path."""

    def __init__(self, root, last_day, people):
        self.resources, self.output, self.last_day = root / "resources", root / "output", last_day
        self.oblik = self.resources / "ОБЛІК.xlsx"
        self.report, self.schedule = self.resources / "report", self.resources / "schedule"
        self.unit = self.resources / "report_unit"
        for folder in (self.report, self.schedule, self.unit, self.output, self.resources / ".ocr"):
            folder.mkdir(parents=True)
        (self.resources / ".ocr" / "кеш.json").write_text("{}")
        (self.output / "ОБЛІК.xlsx").write_text("минулий результат")
        _write_oblik(self.oblik, last_day, people)

    def add_report(self, day, groups=()):
        write_daily_report(self.report / f"{day:%d.%m.%Y} - щоденний рапорт.docx", groups=groups)

    def closed(self):
        return nm.closed_month_timesheet(self.last_day, str(self.oblik), "Табель", str(self.report))

    def prepare(self, removed=()):
        return nm.prepare_new_month(
            self.closed(), removed, str(self.oblik), str(self.resources), str(self.output),
            str(self.resources / "архів"), str(self.report), str(self.schedule), (str(self.unit),))

    def files(self):
        return {str(path.relative_to(self.resources.parent)): path.read_bytes()
                for path in self.resources.parent.rglob("*") if path.is_file()}


def _departed(name, day):
    return [("ВИБУЛИ зі складу сил та засобів корпусу A0000:",
             [("У відпустку:", DEPARTURE_HEADER, [["1", "матрос", name, "Посада", f"{day:%d.%m.%Y}", "Вибув"]])])]


@pytest.mark.parametrize("last_day, expected_last", [
    (date(2026, 12, 31), date(2027, 1, 31)),  # зміна року, днів порівну
    (date(2027, 1, 31), date(2027, 2, 28)),  # колонок менше
    (date(2027, 2, 28), date(2027, 3, 31)),  # колонок більше
    (date(2028, 1, 31), date(2028, 2, 29)),
])
def test_new_oblik_starts_with_the_statuses_of_the_last_day(tmp_path, last_day, expected_last):
    """Базова колонка - статуси на останній день (зміна з рапорту, вписане
    вручну, без змін), далі порожньо; підстави - біля тих самих людей."""
    days = _month_days(last_day)
    project = _Project(tmp_path, last_day, {
        _FIRST: {days[0]: "РВЗ"}, _SECOND: {days[0]: "РВЗ", days[5]: "ВД"}, _THIRD: {days[0]: "СЗЧ"}})
    project.add_report(days[3], _departed(_FIRST, days[3]))
    project.add_report(last_day)

    result = project.prepare()

    ws = load_workbook(project.oblik)["Табель"]
    header = [cell.value for cell in ws[1]]
    new_days = [value.date() for value in header if isinstance(value, datetime)]
    assert new_days == [last_day] + [last_day + timedelta(days=number)
                                     for number in range(1, (expected_last - last_day).days + 1)]
    assert header[-1] == "ПІДСТАВИ СПЕЦКОНТИНГЕНТУ" and len(header) == 4 + len(new_days) + 1
    rows = {row[3]: row for row in ws.iter_rows(min_row=2, values_only=True)}
    assert {name: row[4] for name, row in rows.items()} == {_FIRST: "ВП", _SECOND: "ВД", _THIRD: "СЗЧ"}
    for name, row in rows.items():
        assert set(row[5:-1]) == {None} and row[-1] == f"підстава {name}"
    assert ws["F2"].fill.fill_type is None  # без кольорів минулого місяця
    assert result.people == 3 and result.removed == [] and result.locked_files == []


def test_filter_of_the_old_month_hides_nobody(tmp_path):
    project = _Project(tmp_path, date(2026, 12, 31), {_FIRST: {}, _SECOND: {}, _THIRD: {}})
    project.add_report(date(2026, 12, 31))

    project.prepare(removed=[_THIRD])

    ws = load_workbook(project.oblik)["Табель"]
    assert not any(dimension.hidden for dimension in ws.row_dimensions.values())
    assert ws.auto_filter.filterColumn == [] and ws.auto_filter.ref.endswith("3")


def test_people_who_left_are_offered_and_only_the_confirmed_are_removed(tmp_path):
    """Звільнені, переведені, загиблі - з галочкою; Розп - без неї."""
    base = date(2026, 11, 30)
    project = _Project(tmp_path, date(2026, 12, 31), {
        _FIRST: {base: "ЗВІЛЬНЕНИЙ"}, _SECOND: {base: "Розп"}, _THIRD: {base: "РВЗ", date(2026, 12, 20): "ПРВДБ"},
        _FOURTH: {base: "РВЗ"}})
    project.add_report(date(2026, 12, 31))

    assert nm.leaving_people(project.closed()) == [
        (_FIRST, "ЗВІЛЬНЕНИЙ", True), (_SECOND, "Розп", False), (_THIRD, "ПРВДБ", True)]

    result = project.prepare(removed=[_FIRST, _THIRD])

    sheet = Timesheet(str(project.oblik), "Табель")
    names = [sheet.ws.cell(row=row, column=4).value for row in sorted(sheet.person_rows().values())]
    assert names == [_SECOND, _FOURTH] and result.removed == [_FIRST, _THIRD] and result.people == 2
    assert [sheet.ws.cell(row=row, column=5).value for row in (2, 3)] == ["Розп", "РВЗ"]


def test_old_month_is_archived_and_its_reports_leave_the_working_folders(tmp_path):
    """Рапорт за 31.12 і відомість за 31.12 (у назві 01.01) потрібні січню."""
    last_day = date(2026, 12, 31)
    project = _Project(tmp_path, last_day, {_FIRST: {}})
    for day in (date(2026, 11, 30), date(2026, 12, 30), last_day):
        project.add_report(day)
    for text in ("30.12.2026", "31.12.2026", "01.01.2027"):
        (project.schedule / f"ВОП-РОП {text}.xlsx").write_text(text)
    for text in ("10.12.2026", "30.12.2026"):
        (project.unit / text).mkdir()
        (project.unit / text / "рапорт.pdf").write_text(text)
    (project.report / "нотатка.docx").write_text("без дати")
    before = project.files()

    result = project.prepare()

    assert Path(result.archive_dir) == project.resources / "архів" / "2026-12"
    archived = {str(path.relative_to(result.archive_dir)): path.read_bytes()
                for path in Path(result.archive_dir).rglob("*") if path.is_file()}
    assert archived == {name: data for name, data in before.items() if ".ocr" not in name}
    assert sorted(os.listdir(project.report)) == ["31.12.2026 - щоденний рапорт.docx", "нотатка.docx"]
    assert os.listdir(project.schedule) == ["ВОП-РОП 01.01.2027.xlsx"]
    assert os.listdir(project.unit) == ["30.12.2026"]
    assert nm.archived_month(date(2026, 12, 5), str(project.resources / "архів")) == result.archive_dir
    assert nm.archived_month(date(2026, 11, 5), str(project.resources / "архів")) is None


def test_second_archive_of_the_same_month_does_not_overwrite_the_first(tmp_path):
    project = _Project(tmp_path, date(2026, 12, 31), {_FIRST: {}})
    project.add_report(date(2026, 12, 31))
    earlier = project.resources / "архів" / "2026-12"
    earlier.mkdir(parents=True)
    (earlier / "важливе.txt").write_text("не чіпати")

    result = project.prepare()

    assert Path(result.archive_dir).name == "2026-12 (2)"
    assert os.listdir(earlier) == ["важливе.txt"]
    assert not (Path(result.archive_dir) / "resources" / "архів").exists()


@pytest.mark.parametrize("broken", ["copy_resources_and_output", "_write_oblik"])
def test_failure_leaves_the_old_month_as_it_was(tmp_path, monkeypatch, broken):
    """Збій посеред переходу: ОБЛІК, рапорти й output - ті самі байти."""
    project = _Project(tmp_path, date(2026, 12, 31), {_FIRST: {}})
    project.add_report(date(2026, 12, 30))
    project.add_report(date(2026, 12, 31))
    before = project.files()

    def fail(*_args, **_kwargs):
        raise OSError("диск заповнений")

    monkeypatch.setattr(nm, broken, fail)
    with pytest.raises(OSError, match="диск заповнений"):
        project.prepare()

    after = {name: data for name, data in project.files().items() if "архів" not in name}
    assert after == before
    assert not any("копіюється" in str(path) for path in tmp_path.rglob("*"))


def test_arrival_after_17_on_the_last_day_goes_on_in_the_new_month(tmp_path):
    """31.12 прибув після 17.00: 31.12 - ППД, а з 01.01 - РВЗ. Перша колонка
    подій не застосовує, і людина лишалася б на ППД увесь січень."""
    last_day = date(2026, 12, 31)
    project = _Project(tmp_path, last_day, {_FIRST: {date(2026, 11, 30): "ВП"}})
    project.add_report(last_day, [("ПРИБУЛИ до складу сил та засобів корпусу A0000:", [(
        "З відпустки:", ARRIVAL_HEADER,
        [["1", "матрос", _FIRST, "Посада", "31.12.2026 після 17.00", "Прибув в район виконання завдань"]])])])
    project.prepare()
    project.add_report(date(2027, 1, 1))

    january = nm.closed_month_timesheet(date(2027, 1, 1), str(project.oblik), "Табель", str(project.report))

    assert [january.ws.cell(row=2, column=col).value for col in (5, 6)] == ["ППД", "РВЗ"]


def test_not_paid_mark_does_not_replace_the_status_of_the_new_month(tmp_path):
    """НеВип - позначка виплат, а не статус: у новий місяць переходить статус
    людини."""
    last_day = date(2026, 12, 31)
    project = _Project(tmp_path, last_day, {_FIRST: {date(2026, 11, 30): "ППД", date(2026, 12, 20): "НеВип"},
                                            _SECOND: {date(2026, 11, 30): "ППД НеВип"}})
    project.add_report(last_day)

    closed = project.closed()

    last_col = closed.date_columns[-1][0]
    assert [closed.ws.cell(row=row, column=last_col).value for row in (2, 3)] == ["ППД", "ППД"]


def test_evening_change_of_the_last_day_from_the_next_report_is_not_lost(tmp_path):
    """Зміна "31.12 після 17.00" приходить рапортом за 01.01, коли грудень уже
    закрито: 31.12 лишається як було, а з 01.01 - новий статус. Вписаний
    вручну на 01.01 статус має перевагу."""
    last_day = date(2026, 12, 31)
    project = _Project(tmp_path, last_day, {_FIRST: {date(2026, 11, 30): "РВЗ"}, _SECOND: {date(2026, 11, 30): "РВЗ"},
                                            _THIRD: {date(2026, 11, 30): "РВЗ"}})
    project.add_report(last_day)
    project.prepare()
    rows = [[str(number), "матрос", name, "Посада", "31.12.2026 після 17.00", "Вибув"]
            for number, name in enumerate((_FIRST, _SECOND), start=1)]
    project.add_report(date(2027, 1, 1), [("ВИБУЛИ зі складу сил та засобів корпусу A0000:",
                                           [("У відпустку:", DEPARTURE_HEADER, rows)])])
    project.add_report(date(2027, 1, 2))
    wb = load_workbook(project.oblik)
    wb["Табель"]["F3"] = "ВД"
    wb.save(project.oblik)

    january = nm.closed_month_timesheet(date(2027, 1, 2), str(project.oblik), "Табель", str(project.report))

    assert [[january.ws.cell(row=row, column=col).value for col in (5, 6, 7)] for row in (2, 3, 4)] == [
        ["РВЗ", "ВП", "ВП"], ["РВЗ", "ВД", "ВД"], ["РВЗ", "РВЗ", "РВЗ"]]


def test_month_words_and_days(tmp_path):
    project = _Project(tmp_path, date(2026, 12, 31), {_FIRST: {}})
    project.add_report(date(2026, 12, 1))

    assert nm.month_text(date(2027, 1, 5)) == "січень 2027"
    assert nm.oblik_days(str(project.oblik), "Табель") == (date(2026, 11, 30), date(2026, 12, 31))
    assert nm.oblik_days(str(project.oblik), "Інший") is None and nm.oblik_days(str(tmp_path / "немає.xlsx")) is None
    assert nm.days_without_report(date(2026, 11, 30), date(2026, 12, 3), str(project.report)) == [
        date(2026, 12, 2), date(2026, 12, 3)]


# ---------------------------------------------------------------- index.py


def _offer(monkeypatch, fetch_date, days, answer=True, archived=None, prepared=True):
    """index._offer_new_month: (чи йти далі, події). Підготовка зсуває days на місяць."""
    events, state = [], {"days": days}

    def prepare(first_day, last_day):
        events.append(("підготувати після", last_day))
        if prepared:
            state["days"] = (last_day, last_day + timedelta(days=31))
        return prepared

    monkeypatch.setattr(index, "oblik_days", lambda: state["days"])
    monkeypatch.setattr(index, "ask_yes_no", lambda question, default: events.append((question, default)) or answer)
    monkeypatch.setattr(index, "_prepare_new_month", prepare)
    monkeypatch.setattr(index, "archived_month", lambda day: archived)
    monkeypatch.setattr(index, "print_yellow", lambda text, where="": events.append(("жовтим", text)))
    return index._offer_new_month(fetch_date), events


_DECEMBER = (date(2026, 11, 30), date(2026, 12, 31))
_QUESTION = ("ОБЛІК.xlsx - за грудень 2026. Підготувати його на січень 2027?", True)


def test_new_month_is_offered_only_when_the_date_is_after_the_oblik(monkeypatch):
    assert _offer(monkeypatch, date(2026, 12, 31), _DECEMBER) == (True, [])
    assert _offer(monkeypatch, date(2027, 1, 1), _DECEMBER) == (
        True, [_QUESTION, ("підготувати після", date(2026, 12, 31))])
    assert _offer(monkeypatch, date(2027, 1, 1), _DECEMBER, answer=False) == (True, [_QUESTION])
    assert _offer(monkeypatch, date(2027, 1, 1), _DECEMBER, prepared=False)[0] is True
    assert _offer(monkeypatch, date(2027, 1, 1), None) == (True, [])


def test_date_of_the_closed_month_says_where_it_is(monkeypatch):
    """Рапортів закритого місяця в робочих теках уже немає: генерація впала б."""
    january = (date(2026, 12, 31), date(2027, 1, 31))
    go_on, events = _offer(monkeypatch, date(2026, 12, 28), january, archived="resources/архів/2026-12")

    assert go_on is False
    ((color, text),) = events
    assert color == "жовтим" and "уже за січень 2027" in text and "resources/архів/2026-12" in text
    assert _offer(monkeypatch, date(2026, 12, 28), january) == (True, [])


def test_without_the_report_of_the_last_day_nothing_is_changed(monkeypatch):
    events = []
    monkeypatch.setattr(index, "days_without_report", lambda first, last: [last])
    monkeypatch.setattr(index, "_sync_reports_from_signal", lambda day: events.append(("Signal по", day)))
    monkeypatch.setattr(index, "print_yellow", lambda text: events.append(text))
    monkeypatch.setattr(index, "prepare_new_month", lambda *_args: pytest.fail("не має викликатися"))

    assert index._prepare_new_month(*_DECEMBER) is False
    assert events[0] == ("Signal по", date(2026, 12, 31)) and "нічого не змінено" in events[1]


def test_new_month_passes_the_unchecked_choice_and_reports_the_result(monkeypatch):
    printed, passed = [], {}
    monkeypatch.setattr(index, "days_without_report", lambda first, last: [])
    # "Ігнорувати" з останнього mis_match.xlsx теж переходить у новий місяць; файли - не справжні.
    monkeypatch.setattr(index, "_apply_ignore_marks", lambda: passed.update(remembered=True) or True)
    monkeypatch.setattr(index, "closed_month_timesheet", lambda day: passed.update(closed=day) or "табель")
    monkeypatch.setattr(index, "leaving_people", lambda sheet: [
        nm.LeavingPerson(_FIRST, "ЗВІЛЬНЕНИЙ", True), nm.LeavingPerson(_SECOND, "Розп", False)])
    monkeypatch.setattr(index, "ask_checked", lambda message, choices: passed.update(choices=choices) or [_FIRST])
    monkeypatch.setattr(index, "prepare_new_month", lambda sheet, removed: passed.update(removed=removed)
                        or nm.NewMonthResult("архів/2026-12", 5, [_FIRST], []))
    monkeypatch.setattr(index, "print_green", printed.append)
    monkeypatch.setattr(index, "print_yellow", printed.append)

    assert index._prepare_new_month(*_DECEMBER) is True
    assert passed == {"choices": [(f"{_FIRST} - ЗВІЛЬНЕНИЙ", _FIRST, True), (f"{_SECOND} - Розп", _SECOND, False)],
                      "removed": [_FIRST], "remembered": True, "closed": date(2026, 12, 31)}
    assert "січень 2027" in printed[0] and "5 людей" in printed[0]
    assert _FIRST in printed[1] and "архів/2026-12" in printed[2] and "Файли БЧС" in printed[3]
