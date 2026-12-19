"""Колонка завдань ОБЛІК.xlsx, яку програма веде сама (content/oblik_columns.py):
завдання з БЧС одразу після ПІБ, і її запис із user_input.py. Синтетичні книги;
ПІБ - вигадані."""
import io
import os
import sys
from datetime import datetime
from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Font

sys.path.append(str(Path(__file__).resolve().parent.parent))

from content.oblik_columns import row_task, set_row_value, tasks_by_pib, write_tasks
from utils.column_names import TASK_COLUMN_NAME
from utils.excel_reader import detect_personel_list_columns_letters, read_datafile, read_optional_pridani_sheet

DAYS = [datetime(2026, 11, day) for day in (1, 2, 3)]
FIRST, SECOND, THIRD = "ПЕРШИЙ Перший Першович", "ДРУГИЙ Другий Другович", "П'ЯТИЙ П'ятий П'ятович"


def _oblik(path, task_header=None, tasks=(), chart=False, pridani=False):
    """Табель: ПІДРОЗДІЛ, ПОСАДА, ЗВАННЯ, ПІБ, [ЗАДАЧІ], [task_header], дні, формула."""
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Табель"
    extra = ["ЗАДАЧІ ПОІМЕНКИ"] + ([task_header] if task_header else [])
    sheet.append(["ПІДРОЗДІЛ", "ПОСАДА", "ЗВАННЯ", "ПІБ", *extra, *DAYS, "ЛІЧБА"])
    first_day = 5 + len(extra)
    for index, (pib, values) in enumerate(((FIRST, [30, 100, 100]), (SECOND, [100, "Задув", "Задув"]),
                                           (THIRD, [100, 100, 30])), start=2):
        task = dict(tasks).get(pib) if task_header else None
        row = ["Підрозділ 1", "Стрілець", "солдат", pib, "довгий опис"] + ([task] if task_header else []) + values
        sheet.append(row + [f"=COUNTIF({_letter(first_day)}{index}:{_letter(first_day + 2)}{index},100)"])
    sheet["D1"].font = Font(bold=True)
    sheet.freeze_panes = "E2"
    sheet.auto_filter.ref = f"A1:{_letter(sheet.max_column)}4"
    if chart:
        bars = BarChart()
        bars.add_data(Reference(sheet, min_col=first_day, min_row=1, max_row=4), titles_from_data=True)
        sheet.add_chart(bars, "Z2")
    if pridani:
        other = workbook.create_sheet("ПРИДАНІ")
        other.append(["№", "ПІДРОЗДІЛ", "В ЯКОМУ ПІДРОЗДІЛІ", "ВІЙСЬКОВЕ ЗВАННЯ", "ПІБ", "ДАТА ПРИБУВ", *DAYS])
        other.append([1, "Інший", "Підрозділ 1", "сержант", "ШОСТИЙ Шостий Шостович", None, 30, 100, "Задув"])
    workbook.save(path)
    return str(path)


def _bchs_file(path, people):
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "БЧС"
    sheet.append([None, None, "ПО ДОКУМЕНТАХ НА ВИПЛАТИ"])
    sheet.append(["№", "Прізвище, ім'я та по батькові", "Бойове завдання яке виконує військовослужбовець"])
    for number, (pib, task) in enumerate(people, start=1):
        sheet.append([number, pib, task])
    os.makedirs(os.path.dirname(path), exist_ok=True)
    workbook.save(path)


def _load(path):
    """openpyxl, відкривши файл за шляхом, тримає його, доки не спрацює збирач
    сміття, - і наступний запис у нього (os.replace) падав би. З байтів - ні."""
    return load_workbook(io.BytesIO(Path(path).read_bytes()))


def _letter(column):
    from openpyxl.utils import get_column_letter
    return get_column_letter(column)


def _column(sheet, header):
    return next(column for column in range(1, sheet.max_column + 1) if sheet.cell(1, column).value == header)


def _values(path, header, sheet="Табель"):
    loaded = _load(path)[sheet]
    column, pib = _column(loaded, header), _column(loaded, "ПІБ")
    return {loaded.cell(row, pib).value: loaded.cell(row, column).value for row in range(2, loaded.max_row + 1)}


# ---------------------------------------------------------------- завдання


def test_existing_task_column_mirrors_bchs(tmp_path):
    """Людина є у БЧС - клітинка як у БЧС (порожньо там - порожньо й тут);
    людини в БЧС немає - клітинка не змінюється (рішення користувача)."""
    path = _oblik(tmp_path / "ОБЛІК.xlsx", TASK_COLUMN_NAME, tasks=[(FIRST, "старе"), (SECOND, "оборона ВОП"),
                                                                    (THIRD, "очиститься")])

    updates = write_tasks(path, ["Табель"], {"ПЕРШИЙ ПЕРШИЙ ПЕРШОВИЧ": " нове\nзавдання ", "ДРУГИЙ ДРУГИЙ ДРУГОВИЧ": "оборона  ВОП",
                                             "ПЯТИЙ ПЯТИЙ ПЯТОВИЧ": "", "СТОРОННІЙ": "чуже"})

    assert [(update.letter, update.created, update.changed) for update in updates] == [
        ("F", False, {"ПЕРШИЙ ПЕРШИЙ ПЕРШОВИЧ": "нове завдання", "ПЯТИЙ ПЯТИЙ ПЯТОВИЧ": ""})]
    assert _values(path, TASK_COLUMN_NAME) == {FIRST: "нове завдання", SECOND: "оборона ВОП", THIRD: None}
    assert _load(path)["Табель"]["J2"].value == "=COUNTIF(G2:I2,100)"


def test_missing_task_column_is_inserted_right_after_pib(tmp_path):
    path = _oblik(tmp_path / "ОБЛІК.xlsx")

    updates = write_tasks(path, ["Табель", "Немає такого"], {"ДРУГИЙ ДРУГИЙ ДРУГОВИЧ": "оборона ВОП",
                                                            "ПЯТИЙ ПЯТИЙ ПЯТОВИЧ": "резерв"})

    assert [(update.letter, update.created, update.at_end) for update in updates] == [("E", True, False)]
    sheet = _load(path)["Табель"]
    assert [sheet.cell(1, column).value for column in range(4, 7)] == ["ПІБ", TASK_COLUMN_NAME, "ЗАДАЧІ ПОІМЕНКИ"]
    assert sheet["E1"].font.bold
    assert sheet["J2"].value == "=COUNTIF(G2:I2,100)"
    assert sheet.freeze_panes == "E2"
    assert _values(path, TASK_COLUMN_NAME) == {FIRST: None, SECOND: "оборона ВОП", THIRD: "резерв"}


def test_people_written_by_hand_are_never_touched(tmp_path):
    path = _oblik(tmp_path / "ОБЛІК.xlsx", TASK_COLUMN_NAME, tasks=[(FIRST, "за посадою"), (SECOND, "старе")])

    write_tasks(path, ["Табель"], {"ПЕРШИЙ ПЕРШИЙ ПЕРШОВИЧ": "", "ДРУГИЙ ДРУГИЙ ДРУГОВИЧ": "нове"},
                skip={"ПЕРШИЙ ПЕРШИЙ ПЕРШОВИЧ"})

    assert _values(path, TASK_COLUMN_NAME) == {FIRST: "за посадою", SECOND: "нове", THIRD: None}


def test_no_column_is_added_where_nobody_has_a_task(tmp_path):
    path = _oblik(tmp_path / "ОБЛІК.xlsx", pridani=True)

    [update] = write_tasks(path, ["Табель", "ПРИДАНІ"], {"ПЕРШИЙ ПЕРШИЙ ПЕРШОВИЧ": "оборона ВОП"})

    assert update.sheet == "Табель"
    assert "Завдання" not in " ".join(str(cell.value) for cell in _load(path)["ПРИДАНІ"][1])


def test_task_column_goes_to_the_end_when_it_cannot_be_inserted(tmp_path):
    path = _oblik(tmp_path / "ОБЛІК.xlsx", chart=True)

    [update] = write_tasks(path, ["Табель"], {"ПЕРШИЙ ПЕРШИЙ ПЕРШОВИЧ": "оборона ВОП"})

    assert (update.letter, update.created, update.at_end) == ("J", True, True)
    assert "drawing" in update.reason
    assert _values(path, TASK_COLUMN_NAME)[FIRST] == "оборона ВОП"
    assert _load(path)["Табель"]["I2"].value == "=COUNTIF(F2:H2,100)"


def test_no_tasks_leave_the_book_untouched(tmp_path):
    path = _oblik(tmp_path / "ОБЛІК.xlsx")
    stamp = os.path.getmtime(path)

    assert write_tasks(path, ["Табель"], {"ПЕРШИЙ ПЕРШИЙ ПЕРШОВИЧ": "  "}) == []
    assert write_tasks(path, ["Табель"], {}) == []
    assert os.path.getmtime(path) == stamp


def test_written_tasks_are_read_back_by_the_project_readers(tmp_path):
    path = _oblik(tmp_path / "ОБЛІК.xlsx", pridani=True)
    write_tasks(path, ["Табель", "ПРИДАНІ"], {"ПЕРШИЙ ПЕРШИЙ ПЕРШОВИЧ": "оборона ВОП", "ШОСТИЙ ШОСТИЙ ШОСТОВИЧ": "резерв"})

    letters = detect_personel_list_columns_letters(path, "Табель", 11, 2026)
    rows = read_datafile(path, "Табель", letters)["rows"]
    pridani = read_optional_pridani_sheet(path, "ПРИДАНІ", 11, 2026)

    assert tasks_by_pib(rows + pridani) == {"ПЕРШИЙ ПЕРШИЙ ПЕРШОВИЧ": "оборона ВОП", "ШОСТИЙ ШОСТИЙ ШОСТОВИЧ": "резерв"}
    assert [row[DAYS[1]] for row in rows] == [100, "Задув", 100]


# ---------------------------------------------------------------- рядки в пам'яті


def test_row_helpers_find_the_column_by_name():
    row = {"ПІБ": FIRST, "Завдання  яке виконує військовослужбовець\nподають в БЧС": " оборона\nВОП "}

    assert row_task(row) == "оборона ВОП"
    assert row_task({"ПІБ": FIRST, TASK_COLUMN_NAME: float("nan")}) is None
    assert row_task({"ПІБ": FIRST}) is None
    set_row_value(row, TASK_COLUMN_NAME, "резерв")
    assert row_task(row) == "резерв" and TASK_COLUMN_NAME not in row
    plain = {"ПІБ": SECOND}
    set_row_value(plain, TASK_COLUMN_NAME, "резерв")
    assert plain == {"ПІБ": SECOND, TASK_COLUMN_NAME: "резерв"}


# ---------------------------------------------------------------- user_input.py


def _rows():
    return [
        {"ПІБ": FIRST, DAYS[0]: 30, DAYS[1]: 100, DAYS[2]: 100},
        {"ПІБ": SECOND, DAYS[0]: 100, DAYS[1]: "Задув", DAYS[2]: "Задув"},
        {"ПІБ": THIRD, DAYS[0]: 100, DAYS[1]: 100, DAYS[2]: 30},
    ]


def test_tasks_from_signal_go_into_the_book_and_the_rows(tmp_path, monkeypatch, capsys):
    import user_input
    from utils import project_settings as ps

    path = _oblik(tmp_path / "ОБЛІК.xlsx", TASK_COLUMN_NAME, tasks=[(THIRD, "лишається")])
    unit = tmp_path / "information_unit"
    fetched = []

    def fetch(days, directory, group, subdivisions):
        fetched.append(days)
        _bchs_file(unit / "02.11.2026" / "Підрозділ 1.xlsx", [(FIRST, "оборона ВОП")])
        _bchs_file(unit / "03.11.2026" / "Підрозділ 1.xlsx", [(FIRST, "чергування на РОП"), (THIRD, None)])
        return {day: ["Підрозділ 1.xlsx"] for day in days}

    monkeypatch.setattr(user_input, "_ask_yes_no", lambda message, default: True)
    monkeypatch.setattr(user_input, "_oblik_path", lambda: path)
    monkeypatch.setattr(user_input, "fetch_bchs_for_days", fetch)
    monkeypatch.setattr(user_input, "INFORMATION_UNIT_DIR", str(unit))
    monkeypatch.setattr(user_input, "BCHS_KEEP_FILE_NAME", "")
    monkeypatch.setattr(user_input, "ENTRY_EXIT_STATUSES", ps.build_entry_exit_statuses({}))
    rows = _rows()
    rows[2][TASK_COLUMN_NAME] = "лишається"

    user_input._update_tasks_from_signal_if_requested({"Табель": rows}, DAYS, {})

    assert fetched == [[DAYS[1], DAYS[2]]]  # вхід 01.11 -> 02.11 і останній день місяця
    # THIRD у БЧС 03.11 є з порожнім завданням - очищено.
    assert _values(path, TASK_COLUMN_NAME) == {FIRST: "чергування на РОП", SECOND: None, THIRD: None}
    assert [row_task(row) for row in rows] == ["чергування на РОП", None, None]
    assert "завдання з БЧС оновлено в 1 клітинках, очищено 1 (у БЧС порожньо)" in capsys.readouterr().out


def test_tasks_from_signal_skip_subdivisions_without_bchs(tmp_path, monkeypatch, capsys):
    import user_input
    from utils import project_settings as ps

    path = _oblik(tmp_path / "ОБЛІК.xlsx", TASK_COLUMN_NAME, tasks=[(THIRD, "за посадою")])
    unit = tmp_path / "information_unit"

    def fetch(days, directory, group, subdivisions):
        _bchs_file(unit / "03.11.2026" / "Підрозділ 1.xlsx", [(FIRST, "оборона ВОП"), (THIRD, None)])
        return {day: ["Підрозділ 1.xlsx"] for day in days}

    monkeypatch.setattr(user_input, "_ask_yes_no", lambda message, default: True)
    monkeypatch.setattr(user_input, "_oblik_path", lambda: path)
    monkeypatch.setattr(user_input, "fetch_bchs_for_days", fetch)
    monkeypatch.setattr(user_input, "INFORMATION_UNIT_DIR", str(unit))
    monkeypatch.setattr(user_input, "BCHS_KEEP_FILE_NAME", "")
    monkeypatch.setattr(user_input, "ENTRY_EXIT_STATUSES", ps.build_entry_exit_statuses({}))
    monkeypatch.setattr(user_input, "ENTRY_EXIT_RECIPIENTS", {"штаб": {"addressee": "Начальнику штабу", "direct": False,
                                                                      "from_bchs": False}})
    rows = _rows()
    rows[2].update({"ПІДРОЗДІЛ": "ШТАБ", TASK_COLUMN_NAME: "за посадою"})

    user_input._update_tasks_from_signal_if_requested({"Табель": rows}, DAYS, {})

    assert _values(path, TASK_COLUMN_NAME) == {FIRST: "оборона ВОП", SECOND: None, THIRD: "за посадою"}
    assert row_task(rows[2]) == "за посадою"


def test_project_readers_release_the_book_before_it_is_written(tmp_path):
    from utils.excel_reader import resolve_sheet_name

    path = _oblik(tmp_path / "ОБЛІК.xlsx", pridani=True)

    assert read_optional_pridani_sheet(path, "ПРИДАНІ", 11, 2026)
    assert resolve_sheet_name(path, "ЛИСТОПАД", ["Табель"]) == "Табель"
    assert write_tasks(path, ["ПРИДАНІ"], {"ШОСТИЙ ШОСТИЙ ШОСТОВИЧ": "резерв"})[0].changed


def test_days_without_bchs_in_signal_are_reported_in_purple(tmp_path, monkeypatch, capsys):
    import user_input
    from utils import project_settings as ps

    path = _oblik(tmp_path / "ОБЛІК.xlsx", TASK_COLUMN_NAME)
    unit = tmp_path / "information_unit"

    def fetch(days, directory, group, subdivisions):
        _bchs_file(unit / "03.11.2026" / "Підрозділ 1.xlsx", [(FIRST, "оборона ВОП")])
        return {day: (["Підрозділ 1.xlsx"] if day == DAYS[2] else []) for day in days}

    monkeypatch.setattr(user_input, "_ask_yes_no", lambda message, default: True)
    monkeypatch.setattr(user_input, "_oblik_path", lambda: path)
    monkeypatch.setattr(user_input, "fetch_bchs_for_days", fetch)
    monkeypatch.setattr(user_input, "INFORMATION_UNIT_DIR", str(unit))
    monkeypatch.setattr(user_input, "BCHS_KEEP_FILE_NAME", "")
    monkeypatch.setattr(user_input, "ENTRY_EXIT_STATUSES", ps.build_entry_exit_statuses({}))

    user_input._update_tasks_from_signal_if_requested({"Табель": _rows()}, DAYS, {})

    assert "\x1b[35mБЧС з Signal: за ці дні файлів у групі немає: 02.11.2026." in capsys.readouterr().out
