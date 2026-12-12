"""Зміни за попередні місяці: один файл resources/changes/changes_MM_ОБЛІК.xlsx на
місяць (аркуші prev, actual і згенерований changes) - sync/changes_folder.py - і
стиль змін, колонка «Стиль» на аркуші changes (sync/change_styles.py)."""
import os
import sys
from datetime import datetime
from pathlib import Path

sys.path.append(str(Path(__file__).resolve().parent.parent))

import pytest
from openpyxl import Workbook, load_workbook

from checker_accounting.checker import SheetRef, check_accounting
from content import report_changes
from content.money_report_helpers import normalize_name
from sync import change_styles, changes_folder
from sync.change_styles import CHANGES_SHEET, STYLE_COLUMN, STYLE_LABELS
from sync.changes_folder import prepare_changes_files

_LABELS = ["ПІДРОЗДІЛ", "ПОСАДА", "ЗВАННЯ", "ПІБ"]
_CATEGORIES = {
    30: {"general": [], "ЖИТТЄДІЯЛЬНІСТЬ": {
        "grounds": [], "use_brs": False, "use_brs_from_selected_folder": False, "exclude_general": [],
        "default": True, "include_to_report": True, "required_basis": False,
    }},
    100: {"general": [], "БД(СЗ)": {
        "grounds": [], "use_brs": False, "use_brs_from_selected_folder": False, "exclude_general": [],
        "default": True, "include_to_report": True, "required_basis": False,
    }},
}
_FIRST = "ПЕРШИЙ Перший Перший"
_SECOND = "ДРУГИЙ Другий Другий"


def _load(path):
    """Книга без відкритого файлу: openpyxl, якому дали шлях, тримає файл до
    збирання сміття, і Windows тоді не дає програмі його замінити."""
    with open(path, "rb") as handle:
        return load_workbook(handle)


def _fill_oblik_sheet(sheet, month, rows):
    sheet.append(_LABELS + [datetime(2026, month, 1), datetime(2026, month, 2)])
    for row in rows:
        sheet.append(["Підрозділ 1", "Стрілець", "солдат", *row])


def _write_oblik(path, month, rows):
    """Окремий файл обліку - як колишні prev_MM_ОБЛІК/actual_MM_ОБЛІК."""
    workbook = Workbook()
    _fill_oblik_sheet(workbook.active, month, rows)
    workbook.save(path)
    return str(path)


def _write_changes_book(path, month, prev_rows, actual_rows):
    """changes_MM_ОБЛІК.xlsx з аркушами prev і actual - як його готує користувач."""
    workbook = Workbook()
    workbook.active.title = "prev"
    _fill_oblik_sheet(workbook.active, month, prev_rows)
    _fill_oblik_sheet(workbook.create_sheet("actual"), month, actual_rows)
    workbook.save(path)
    return str(path)


def _month_pair(root, month, prev_rows, actual_rows):
    """Як prepare_changes_files для одного файлу: аркуші prev/actual і
    згенерований аркуш changes з колонкою «Стиль»."""
    token = f"{month:02d}"
    path = _write_changes_book(root / f"changes_{token}_ОБЛІК.xlsx", month, prev_rows, actual_rows)
    pair = {"month_token": token, "prev_path": SheetRef(path, "prev"), "actual_path": SheetRef(path, "actual"),
            "changes_path": path}
    check_accounting(output_path=path, output_sheet=CHANGES_SHEET, file_paths=[pair["prev_path"], pair["actual_path"]],
                     extra_person_columns=(STYLE_COLUMN,))
    return pair


def _changes_sheet(path):
    return _load(path)[CHANGES_SHEET]


def _styles_in_file(path):
    """{ПІБ: текст клітинки «Стиль»} на аркуші changes - лише клітинки з ПІБ."""
    sheet = _changes_sheet(path)
    header = [cell.value for cell in sheet[1]]
    pib_column, style_column = header.index("ПІБ") + 1, header.index(STYLE_COLUMN) + 1
    return {
        sheet.cell(row=row, column=pib_column).value: sheet.cell(row=row, column=style_column).value
        for row in range(2, sheet.max_row + 1) if sheet.cell(row=row, column=pib_column).value
    }


def _set_style(path, pib, text):
    """Як користувач: обрати стиль у клітинці «Стиль» аркуша changes і зберегти файл."""
    workbook = _load(path)
    sheet = workbook[CHANGES_SHEET]
    header = [cell.value for cell in sheet[1]]
    for row in range(2, sheet.max_row + 1):
        if sheet.cell(row=row, column=header.index("ПІБ") + 1).value == pib:
            sheet.cell(row=row, column=header.index(STYLE_COLUMN) + 1).value = text
    workbook.save(path)


@pytest.fixture
def month_july(monkeypatch):
    monkeypatch.setattr(report_changes, "MONTH", "07")
    monkeypatch.setattr(report_changes, "YEAR", "2026")
    monkeypatch.setattr(report_changes, "MONEY_REPORT_CATEGORIES", _CATEGORIES)


class _FakeChecklist:
    """CheckboxPrompt вибору стилю: запам'ятовує, що показано, і "позначає" choose(choices)."""
    shown = []

    def __init__(self, message, choices, instruction=""):
        self.message, self.choices = message, choices
        _FakeChecklist.shown.append(self)

    def execute(self):
        return _FakeChecklist.choose(self.choices)


# -------------------------
# Один файл на місяць: аркуші prev, actual і changes
# -------------------------
def test_prepare_writes_the_changes_sheet_into_the_same_file(tmp_path, capsys):
    """Підтверджено користувачем: у resources/changes - лише changes_MM_ОБЛІК.xlsx,
    у ньому аркуші prev і actual (дані), а аркуш changes програма створює сама."""
    changes_dir = tmp_path / "changes"
    changes_dir.mkdir()
    path = _write_changes_book(changes_dir / "changes_06_ОБЛІК.xlsx", 6, [[_FIRST, None, None]], [[_FIRST, 100, 100]])

    pairs = prepare_changes_files(str(tmp_path))

    assert os.listdir(changes_dir) == ["changes_06_ОБЛІК.xlsx"]
    assert pairs == [{
        "month_token": "06", "prev_path": SheetRef(path, "prev"), "actual_path": SheetRef(path, "actual"),
        "changes_path": path, "saved_change_styles": {},
    }]
    workbook = _load(path)
    assert workbook.sheetnames == ["prev", "actual", CHANGES_SHEET]
    assert workbook.active.title == CHANGES_SHEET
    sheet = workbook[CHANGES_SHEET]
    header = [cell.value for cell in sheet[1]]
    assert header[:7] == ["Файл", "ПІДРОЗДІЛ", "ПОСАДА", "ЗВАННЯ", "ПІБ", STYLE_COLUMN, datetime(2026, 6, 1)]
    assert [sheet.cell(row=row, column=1).value for row in (2, 3)] == ["prev", "actual"]
    assert "F2:F3" in {str(merged) for merged in sheet.merged_cells.ranges}
    # prev/actual не змінились.
    assert [cell.value for cell in workbook["actual"][2]] == ["Підрозділ 1", "Стрілець", "солдат", _FIRST, 100, 100]


def test_changes_sheet_is_replaced_on_every_run_and_stays_single(tmp_path):
    changes_dir = tmp_path / "changes"
    changes_dir.mkdir()
    path = _write_changes_book(changes_dir / "changes_06_ОБЛІК.xlsx", 6, [[_FIRST, 30, 30]], [[_FIRST, 100, 100]])

    prepare_changes_files(str(tmp_path))
    prepare_changes_files(str(tmp_path))

    assert _load(path).sheetnames == ["prev", "actual", CHANGES_SHEET]


def test_book_without_actual_sheet_is_skipped_with_a_hint(tmp_path, capsys):
    changes_dir = tmp_path / "changes"
    changes_dir.mkdir()
    workbook = Workbook()
    workbook.active.title = "prev"
    _fill_oblik_sheet(workbook.active, 6, [[_FIRST, 30, 30]])
    workbook.save(changes_dir / "changes_06_ОБЛІК.xlsx")

    assert prepare_changes_files(str(tmp_path)) == []
    assert "немає аркуша «actual»" in capsys.readouterr().out


def test_book_open_in_excel_is_not_closed_and_the_month_still_counts(tmp_path, monkeypatch, capsys):
    """У файлі - дані користувача: відкритий в Excel файл НЕ закривається (його
    незбережене пропало б), аркуш changes лише не оновлюється, а рапорт однаково
    будується з prev/actual."""
    changes_dir = tmp_path / "changes"
    changes_dir.mkdir()
    path = _write_changes_book(changes_dir / "changes_06_ОБЛІК.xlsx", 6, [[_FIRST, 30, 30]], [[_FIRST, 100, 100]])
    before = Path(path).read_bytes()
    closed = []
    import utils.excel_writer as excel_writer

    monkeypatch.setattr(excel_writer, "_close_excel_workbook_if_open", lambda file_path: closed.append(file_path))

    def replace(_source, _target):
        raise PermissionError("файл відкрито в Excel")

    monkeypatch.setattr("checker_accounting.checker.os.replace", replace)

    pairs = prepare_changes_files(str(tmp_path))

    assert [pair["month_token"] for pair in pairs] == ["06"]
    assert Path(path).read_bytes() == before
    assert closed == []
    assert "не оновлено" in capsys.readouterr().out
    assert os.listdir(changes_dir) == ["changes_06_ОБЛІК.xlsx"]


def test_old_month_folder_is_folded_into_one_book(tmp_path, capsys):
    """Колишній вигляд (changes/MM/prev_MM_ОБЛІК.xlsx + actual_MM_ОБЛІК.xlsx +
    згенерований changes_MM_ОБЛІК.xlsx) складається в один файл
    changes/changes_MM_ОБЛІК.xlsx - ті самі люди й дні, - а тека прибирається."""
    changes_dir = tmp_path / "changes"
    month_dir = changes_dir / "06"
    month_dir.mkdir(parents=True)
    prev = _write_oblik(month_dir / "prev_06_ОБЛІК.xlsx", 6, [[_FIRST, None, None], [_SECOND, 30, 30]])
    actual = _write_oblik(month_dir / "actual_06_ОБЛІК.xlsx", 6, [[_FIRST, 100, 100], [_SECOND, 100, 100]])
    expected = {"prev": changes_folder._read_check_file(prev), "actual": changes_folder._read_check_file(actual)}
    _write_oblik(month_dir / "changes_06_ОБЛІК.xlsx", 6, [])  # колишній згенерований файл звірки

    pairs = prepare_changes_files(str(tmp_path))

    assert os.listdir(changes_dir) == ["changes_06_ОБЛІК.xlsx"]
    book = str(changes_dir / "changes_06_ОБЛІК.xlsx")
    assert _load(book).sheetnames == ["prev", "actual", CHANGES_SHEET]
    for role in ("prev", "actual"):
        assert changes_folder._read_check_file(SheetRef(book, role)) == expected[role]
    assert [pair["month_token"] for pair in pairs] == ["06"]
    assert "складено в один файл" in capsys.readouterr().out


def test_old_month_folder_is_left_alone_when_the_book_already_exists(tmp_path, capsys):
    changes_dir = tmp_path / "changes"
    month_dir = changes_dir / "06"
    month_dir.mkdir(parents=True)
    _write_oblik(month_dir / "prev_06_ОБЛІК.xlsx", 6, [[_FIRST, 30, 30]])
    _write_oblik(month_dir / "actual_06_ОБЛІК.xlsx", 6, [[_FIRST, 100, 100]])
    _write_changes_book(changes_dir / "changes_06_ОБЛІК.xlsx", 6, [[_SECOND, 30, 30]], [[_SECOND, 100, 100]])

    prepare_changes_files(str(tmp_path))

    assert sorted(os.listdir(month_dir)) == ["actual_06_ОБЛІК.xlsx", "prev_06_ОБЛІК.xlsx"]
    assert "теку не чіпаю" in capsys.readouterr().out


def test_old_month_folder_that_does_not_read_back_the_same_is_kept(tmp_path, monkeypatch, capsys):
    changes_dir = tmp_path / "changes"
    month_dir = changes_dir / "06"
    month_dir.mkdir(parents=True)
    _write_oblik(month_dir / "prev_06_ОБЛІК.xlsx", 6, [[_FIRST, 30, 30]])
    _write_oblik(month_dir / "actual_06_ОБЛІК.xlsx", 6, [[_FIRST, 100, 100]])
    real_read = changes_folder._read_check_file
    monkeypatch.setattr(changes_folder, "_read_check_file",
                        lambda source, *args: ([], set()) if isinstance(source, SheetRef) else real_read(source, *args))

    changes_folder._migrate_old_month_folders(str(changes_dir))

    assert os.listdir(changes_dir) == ["06"]
    assert sorted(os.listdir(month_dir)) == ["actual_06_ОБЛІК.xlsx", "prev_06_ОБЛІК.xlsx"]
    assert "без втрат" in capsys.readouterr().out


# -------------------------
# Стиль змін - колонка «Стиль» на аркуші changes
# -------------------------
def test_style_from_text_understands_both_styles_and_empty():
    assert change_styles.style_from_text("Як у звичайному рапорті") == report_changes.STYLE_REGULAR
    assert change_styles.style_from_text("Як у звичайному рапорті (вибрано)") == report_changes.STYLE_REGULAR
    assert change_styles.style_from_text("  звичайний ") == report_changes.STYLE_REGULAR
    assert change_styles.style_from_text("Зміни до наказу") == report_changes.STYLE_CHANGES
    assert change_styles.style_from_text(None) is None
    with pytest.raises(ValueError):
        change_styles.style_from_text("щось інше")


def test_style_chosen_in_the_same_run_goes_into_the_report_and_the_changes_sheet(tmp_path, monkeypatch, capsys, month_july):
    """Двічі запускати скрипт не треба: "Так - тут, списком" - вибране одразу
    діє в цьому рапорті й записується в колонку «Стиль»."""
    pair = _month_pair(tmp_path, 6, [[_FIRST, None, None], [_SECOND, 30, 30]], [[_FIRST, 100, 100], [_SECOND, 100, 100]])
    asked = []
    monkeypatch.setattr(change_styles, "_ask_change_mode",
                        lambda label, _path: asked.append(label) or change_styles.CHANGE_IN_LIST)
    _FakeChecklist.shown = []
    # Позначено "як у звичайному рапорті" лише ДРУГОГО (ПЕРШОГО знято).
    _FakeChecklist.choose = staticmethod(lambda choices: [normalize_name(_SECOND)])
    monkeypatch.setattr(change_styles, "CheckboxPrompt", _FakeChecklist)

    change_styles.apply_change_styles([pair])

    assert asked == ["06 (червень)"]
    # Спершу позначено автоматичний вибір: ПЕРШИЙ - звичайний рапорт, ДРУГИЙ - ні.
    assert [(choice["value"], choice["enabled"]) for choice in _FakeChecklist.shown[0].choices] == [
        (normalize_name(_FIRST), True), (normalize_name(_SECOND), False),
    ]
    assert f"{_FIRST} - було: порожньо; стало: 100 - 2 днів" in _FakeChecklist.shown[0].choices[0]["name"]
    expected = {normalize_name(_FIRST): report_changes.STYLE_CHANGES, normalize_name(_SECOND): report_changes.STYLE_REGULAR}
    assert pair["change_styles"] == expected
    assert _styles_in_file(pair["changes_path"]) == {
        _FIRST: "Зміни до наказу (вибрано)", _SECOND: "Як у звичайному рапорті (вибрано)",
    }
    assert "як у звичайному рапорті - 1, зміни до наказу - 1 (з них вибрано вручну - 2)" in capsys.readouterr().out
    assert _load(pair["changes_path"]).sheetnames == ["prev", "actual", CHANGES_SHEET]

    entries = report_changes.build_changes_entries([], _CATEGORIES, changes_file_pairs=[pair])
    assert [[row["ПІБ"] for row in add_rows] for _point, _number, _exclude, add_rows in entries[0]["appendix_pairs"]] == [[_FIRST]]
    assert [[row["ПІБ"] for row in section["rows"]] for section in entries[0]["extra_points"]] == [[_SECOND]]


def test_style_chosen_in_the_changes_sheet_applies_in_the_same_run(tmp_path, monkeypatch, capsys, month_july):
    """Людей багато - зручніше у файлі: "Так - у файлі" відкриває
    changes_MM_ОБЛІК.xlsx, користувач обирає в колонці «Стиль» навпроти ПІБ,
    зберігає, закриває й натискає Enter - і вибране одразу діє в цьому ж
    запуску, а в колонці з'являється позначка "(вибрано)"."""
    pair = _month_pair(tmp_path, 6, [[_FIRST, None, None], [_SECOND, 30, 30]], [[_FIRST, 100, 100], [_SECOND, 100, 100]])
    opened, steps = [], []
    monkeypatch.setattr(change_styles, "_ask_change_mode", lambda *_args: change_styles.CHANGE_IN_FILE)
    monkeypatch.setattr(change_styles, "open_file", lambda path: opened.append(path))

    def user_edits_the_file_and_presses_enter(message):
        steps.append(dict(_styles_in_file(pair["changes_path"])))
        _set_style(pair["changes_path"], _SECOND, STYLE_LABELS[report_changes.STYLE_REGULAR])
        steps.append(message)

    monkeypatch.setattr(change_styles, "_wait_for_enter", user_edits_the_file_and_presses_enter)

    change_styles.apply_change_styles([pair])

    assert opened == [pair["changes_path"]]
    # На момент відкриття в колонці вже стоїть автоматичний вибір.
    assert steps[0] == {_FIRST: "Як у звичайному рапорті (автоматично)", _SECOND: "Зміни до наказу (автоматично)"}
    assert "на аркуші «changes»" in steps[1] and "збережіть і закрийте файл" in steps[1]
    assert pair["change_styles"] == {normalize_name(_SECOND): report_changes.STYLE_REGULAR}
    assert _styles_in_file(pair["changes_path"]) == {
        _FIRST: "Як у звичайному рапорті (автоматично)", _SECOND: "Як у звичайному рапорті (вибрано)",
    }
    assert "як у звичайному рапорті - 2, зміни до наказу - 0 (з них вибрано вручну - 1)" in capsys.readouterr().out

    entries = report_changes.build_changes_entries([], _CATEGORIES, changes_file_pairs=[pair])
    assert entries[0]["appendix_pairs"] == []
    assert [[row["ПІБ"] for row in section["rows"]] for section in entries[0]["extra_points"]] == [[_FIRST, _SECOND]]


def test_answer_no_keeps_the_automatic_style_and_marks_it_in_the_sheet(tmp_path, monkeypatch, capsys, month_july):
    pair = _month_pair(tmp_path, 6, [[_FIRST, None, None], [_SECOND, 30, 30]], [[_FIRST, 100, 100], [_SECOND, 100, 100]])
    monkeypatch.setattr(change_styles, "_ask_change_mode", lambda *_args: change_styles.CHANGE_NONE)

    change_styles.apply_change_styles([pair])

    assert pair["change_styles"] == {}
    assert _styles_in_file(pair["changes_path"]) == {
        _FIRST: "Як у звичайному рапорті (автоматично)", _SECOND: "Зміни до наказу (автоматично)",
    }
    out = capsys.readouterr().out
    assert "як у звичайному рапорті - 1, зміни до наказу - 1." in out
    assert pair["changes_path"] in out


def test_chosen_style_survives_the_next_run_when_the_changes_sheet_is_recreated(tmp_path, monkeypatch, month_july):
    """Аркуш changes перестворюється при кожному запуску - вибране зчитується з
    нього ще до того й діє далі; "(автоматично)" - не вибір."""
    changes_dir = tmp_path / "changes"
    changes_dir.mkdir()
    _write_changes_book(changes_dir / "changes_06_ОБЛІК.xlsx", 6,
                        [[_FIRST, None, None], [_SECOND, 30, 30]], [[_FIRST, 100, 100], [_SECOND, 100, 100]])
    monkeypatch.setattr(change_styles, "_ask_change_mode", lambda *_args: change_styles.CHANGE_NONE)

    first_run = prepare_changes_files(str(tmp_path))
    assert first_run[0]["saved_change_styles"] == {}
    change_styles.apply_change_styles(first_run)
    _set_style(first_run[0]["changes_path"], _SECOND, STYLE_LABELS[report_changes.STYLE_REGULAR])  # вибір у самому файлі

    second_run = prepare_changes_files(str(tmp_path))
    change_styles.apply_change_styles(second_run)

    assert second_run[0]["saved_change_styles"] == {normalize_name(_SECOND): report_changes.STYLE_REGULAR}
    assert second_run[0]["change_styles"] == {normalize_name(_SECOND): report_changes.STYLE_REGULAR}
    assert _styles_in_file(second_run[0]["changes_path"])[_SECOND] == "Як у звичайному рапорті (вибрано)"
    assert os.listdir(changes_dir) == ["changes_06_ОБЛІК.xlsx"]


def test_checklist_starts_from_the_saved_choice():
    """Повторний запуск: у списку вже позначено те, що вибрано минулого разу."""
    candidates = [
        {"ПІБ": _FIRST, "prev": "порожньо", "actual": "100 - 2 днів", "auto": report_changes.STYLE_REGULAR},
        {"ПІБ": _SECOND, "prev": "30 - 2 днів", "actual": "100 - 2 днів", "auto": report_changes.STYLE_CHANGES},
    ]
    overrides = {normalize_name(_SECOND): report_changes.STYLE_REGULAR}
    _FakeChecklist.shown = []
    _FakeChecklist.choose = staticmethod(lambda choices: [choice["value"] for choice in choices if choice["enabled"]])
    original = change_styles.CheckboxPrompt
    change_styles.CheckboxPrompt = _FakeChecklist
    try:
        result = change_styles.choose_styles("06 (червень)", candidates, overrides)
    finally:
        change_styles.CheckboxPrompt = original

    assert [choice["enabled"] for choice in _FakeChecklist.shown[0].choices] == [True, True]
    assert result == overrides  # Enter без змін - вибір той самий


def test_unknown_style_text_is_reported_and_the_automatic_style_is_used(tmp_path, capsys):
    pair = _month_pair(tmp_path, 6, [[_FIRST, None, None]], [[_FIRST, 100, 100]])
    _set_style(pair["changes_path"], _FIRST, "нова редакція?")

    assert change_styles.read_saved_styles(pair["changes_path"]) == {}
    assert _FIRST in capsys.readouterr().out


def test_changes_file_open_in_excel_keeps_the_choice_for_this_report(tmp_path, monkeypatch, capsys, month_july):
    pair = _month_pair(tmp_path, 6, [[_FIRST, None, None]], [[_FIRST, 100, 100]])
    before = Path(pair["changes_path"]).read_bytes()
    monkeypatch.setattr(change_styles, "_ask_change_mode", lambda *_args: change_styles.CHANGE_NONE)

    def replace(_source, _target):
        raise PermissionError("файл відкрито в Excel")

    monkeypatch.setattr(change_styles.os, "replace", replace)

    change_styles.apply_change_styles([pair])

    assert Path(pair["changes_path"]).read_bytes() == before
    assert "відкрито в Excel" in capsys.readouterr().out
    assert os.listdir(tmp_path) == ["changes_06_ОБЛІК.xlsx"]


def test_month_without_changes_is_reported_without_a_question(tmp_path, monkeypatch, capsys, month_july):
    pair = _month_pair(tmp_path, 6, [[_SECOND, 30, 30]], [[_SECOND, 30, 30]])
    monkeypatch.setattr(change_styles, "_ask_change_mode", lambda *_args: pytest.fail("без змін питати нема про що"))

    change_styles.apply_change_styles([pair])

    assert pair["change_styles"] == {}
    assert "Зміни за 06 (червень): у пунктах 100/50/30 змін немає" in capsys.readouterr().out


def test_every_previous_month_gets_its_own_line_and_choice(tmp_path, monkeypatch, capsys):
    """Кожен попередній місяць - свій рядок у консолі (найближчий першим), своя
    колонка «Стиль» на аркуші changes свого файлу й свій вибір."""
    monkeypatch.setattr(report_changes, "MONTH", "08")
    monkeypatch.setattr(report_changes, "YEAR", "2026")
    monkeypatch.setattr(report_changes, "MONEY_REPORT_CATEGORIES", _CATEGORIES)
    monkeypatch.setattr(change_styles, "_ask_change_mode", lambda *_args: change_styles.CHANGE_NONE)
    pairs = [
        _month_pair(tmp_path, 5, [[_FIRST, 30, 30]], [[_FIRST, 30, 30]]),
        _month_pair(tmp_path, 7, [[_FIRST, None, None]], [[_FIRST, 100, 100]]),
        _month_pair(tmp_path, 6, [[_SECOND, 30, 30]], [[_SECOND, 100, 100]]),
    ]

    change_styles.apply_change_styles(pairs)

    lines = [line for line in capsys.readouterr().out.splitlines() if "Зміни за" in line]
    assert [line.split("Зміни за ")[1][:13] for line in lines] == ["07 (липень): ", "06 (червень):", "05 (травень):"]
    assert "як у звичайному рапорті - 1, зміни до наказу - 0" in lines[0]
    assert "як у звичайному рапорті - 0, зміни до наказу - 1" in lines[1]
    assert "змін немає" in lines[2]
    assert _styles_in_file(str(tmp_path / "changes_07_ОБЛІК.xlsx")) == {_FIRST: "Як у звичайному рапорті (автоматично)"}
    assert _styles_in_file(str(tmp_path / "changes_06_ОБЛІК.xlsx")) == {_SECOND: "Зміни до наказу (автоматично)"}
    assert _styles_in_file(str(tmp_path / "changes_05_ОБЛІК.xlsx")) == {_FIRST: None}
