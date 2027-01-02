"""Книга налаштувань resources/НАЛАШТУВАННЯ.xlsx (utils/project_settings.py,
utils/settings_migration.py, sync/stage_folder.py) - на синтетичних книгах у
tmp_path, без справжніх resources/."""
import importlib.util
import json
import io
import os
import re
import shutil
import subprocess
from datetime import date, datetime
from pathlib import Path

import pytest
from openpyxl import load_workbook

from utils import project_settings as ps
from utils import settings_book as sb
from utils import settings_migration as sm

_PROJECT_DIR = Path(__file__).resolve().parent.parent
_DAY = "NUMBER_OF_DOCUMENTS_BRS_EVERY_DAY"
_WEEK = "NUMBER_OF_DOCUMENTS_BRS_EVERY_WEEK"
_SAVE = "NUMBER_OF_DOCUMENTS_BRS_SAVE"
_TODAY = "27.11.2026"


def _sample_module():
    spec = importlib.util.spec_from_file_location("money_generate_sample", _PROJECT_DIR / "resources_example" / "generate_sample.py")
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


def _without_row_numbers(settings):
    def strip(value):
        if isinstance(value, list) and value and isinstance(value[0], dict):
            return [{key: item for key, item in row.items() if key != "_row"} for row in value]
        return value
    return {
        key: ({name: strip(rows) for name, rows in value.items()} if key == "numbers" else strip(value))
        for key, value in settings.items()
    }


@pytest.fixture(scope="module")
def sample():
    return _sample_module().settings_example(datetime(2026, 11, 27))


def _write(tmp_path, settings):
    path = tmp_path / sb.SETTINGS_FILE_NAME
    ps.write_settings(str(path), settings)
    return path


def _headers(sheet):
    return {cell.value: cell.column for cell in sheet[sb.HEADER_ROW] if cell.value}


def _locate(workbook, table, header):
    """(аркуш, {заголовок: колонка}, рядки даних) таблиці table книги: на
    аркуші з кількома таблицями - від смуги "■ table" до наступної смуги;
    рядок заголовків - перший рядок таблиці, де є заголовок header."""
    sheet_name, section, _legacy = ps._where(table)
    sheet, _label, first_row, last_row = sb.locate_table(workbook, sheet_name, section)
    last_row = last_row or sheet.max_row
    for row in range(first_row, last_row + 1):
        headers = {cell.value: cell.column for cell in sheet[row] if isinstance(cell.value, str)}
        if header in headers:
            return sheet, headers, range(row + 1, last_row + 1)
    raise AssertionError(f"у таблиці {table} немає заголовка {header}")


def _edit_row(path, table, match, header, value):
    """Записує value в колонку header першого рядка таблиці table, у якому
    колонки з match мають ці значення. Повертає номер рядка (для повідомлень
    про помилку)."""
    workbook = sb.load_editable(str(path))
    sheet, headers, rows = _locate(workbook, table, next(iter(match)))
    for row in rows:
        if all(sb.cell_text(sheet.cell(row=row, column=headers[name]).value) == str(wanted) for name, wanted in match.items()):
            sheet.cell(row=row, column=headers[header]).value = value
            workbook.save(path)
            return row
    raise AssertionError(f"у таблиці {table} немає рядка {match}")


# --- зразок -----------------------------------------------------------------


def test_generate_sample_creates_readable_resources_once(tmp_path, capsys):
    module = _sample_module()
    target = tmp_path / "resources"

    module.main(str(target))

    assert sorted(path.name for path in target.iterdir()) == sorted(["НАЛАШТУВАННЯ.xlsx", "ОБЛІК.xlsx"])
    settings = ps.read_settings(str(target / "НАЛАШТУВАННЯ.xlsx"))
    assert _without_row_numbers(settings) == module.settings_example()
    positions = [row[1] for row in load_workbook(target / "ОБЛІК.xlsx").worksheets[0].iter_rows(min_row=2, values_only=True)]
    # Без командира й начальника штабу БР не згенерувати - зразок має працювати з коробки.
    assert settings["general"]["HIGHER_COMMANDER_TITLE"] in positions
    assert settings["general"]["COMMANDER_TITLE"] in positions

    settings_bytes = (target / "НАЛАШТУВАННЯ.xlsx").read_bytes()
    module.main(str(target))
    assert (target / "НАЛАШТУВАННЯ.xlsx").read_bytes() == settings_bytes
    assert capsys.readouterr().out.count("вже існує") == 2


def test_sample_subdivisions_cover_every_subdivision_of_the_sample_roster(sample):
    built = ps.build_constants(sample, _TODAY)
    roster_keys = {ps.section_key(person[0]) for person in _sample_module().PEOPLE}
    section_keys = {part for key in built.PARAGRAPH_MAP for part in key.split(", ")}

    assert roster_keys <= section_keys


# --- побудова структур constants.py -------------------------------------------


def test_built_categories_have_the_shape_constants_used_to_have(sample):
    built = ps.build_constants(sample, _TODAY)
    categories = built.MONEY_REPORT_CATEGORIES

    assert list(categories)[:4] == [30, 50, 100, "РТГр_100"]
    assert categories[30]["general"] == [{"start": "01.10.2026", "end": _TODAY, "lines": ["ЖБД (Справа №0т)"]}]
    assert categories[100]["general"] == built.MONEY_REPORT_GENERAL_REFERENCES_LOG_WAR + built.MONEY_REPORT_GENERAL_REFERENCES_BN
    assert categories["РТГр_100"]["РТГр"]["exclude_general"] == "all"
    assert categories["NOT_PAID"]["column_basis_from_tracking"] == "ПІДСТАВИ ДЛЯ НЕ ВИПЛАТИ"
    assert categories["100_БПШП"]["БПШП|100_БПШП|100_ШПБП"]["column_basis_from_tracking"] == ("ПІДСТАВИ ШПБП", "ПІДСТАВИ БПШП")
    assert categories[10]["ЖИТТЄДІЯЛЬНІСТЬ"] == {
        "grounds": [], "use_brs": False, "use_brs_from_selected_folder": False, "exclude_general": [],
        "default": True, "generate_br": False, "include_to_report": True, "required_basis": False,
        "column_basis_from_tracking": "ПІДСТАВИ 10К",
    }
    assert list(built.COMMANDER_MONEY_REPORT_CATEGORIES[100]) == ["general", "ОБОРОНА"]


def test_references_keep_ids_and_open_ends_run_until_today(sample):
    built = ps.build_constants(sample, _TODAY)

    assert built.MONEY_REPORT_GENERAL_REFERENCES_LOG_WAR == [
        {"start": "01.10.2026", "end": "14.11.2026", "lines": ["ЖБД 0 бат 00 обрбр №000дск/1 від 01.10.2026"], "id": "JBD_1"},
        {"start": "15.11.2026", "end": _TODAY, "lines": ["ЖБД 0 бат 00 обрбр №000дск/2 від 15.11.2026"], "id": "JBD_2"},
    ]
    assert built.MONEY_REPORT_CHANGES_ORDER_REFERENCES == [
        {"start": "01.10.2026", "end": "31.10.2026", "lines": ["№0000 від 01.11.2026"], "id": "C_1"},
    ]


def test_only_higher_hq_rows_are_in_br_hight_unit(sample):
    built = ps.build_constants(sample, _TODAY)

    assert list(built.BR_HIGHT_UNIT) == ["Бригада загальні", "ЖИТТЄДІЯЛЬНІСТЬ", "РТГр"]
    assert len(built.BR_HIGHT_UNIT["ЖИТТЄДІЯЛЬНІСТЬ"]) == 2


def test_texts_subdivisions_and_task_variants(sample):
    built = ps.build_constants(sample, _TODAY)

    assert built.SEQUENCE == ["Підрозділ 1", "Підрозділ 2", "Підрозділ 3"]
    assert built.SUBDIVISION_REPORT_CATEGORIES == {"підрозділ3": "МЕДИК"}
    assert list(built.PARAGRAPH_MAP) == ["підрозділ1", "підрозділ2", "підрозділ3", "підрозділ4, підрозділ5"]
    assert "{coordinates}" in built.PARAGRAPH_MAP["підрозділ4, підрозділ5"]
    assert [len(variant) for variant in built.TASK_ORDER_VARIANTS] == [2, 2]
    assert built.MONEY_REPORT_STATIC["REPORT_TITLE"] == "РАПОРТ"
    assert set(built.MONEY_REPORT_STATIC["SECTIONS"]) >= {str(point) for point in built.MONEY_REPORT_CATEGORIES}
    assert "РТГр_100" not in built.MONEY_REPORT_STATIC["COMMANDER_SECTIONS"]  # порожня клітинка - тексту немає


@pytest.mark.parametrize("name, key", [("1 альфа", "1альфа"), ("Гама , Епсилон", "гама, епсилон"), ("бета", "бета")])
def test_section_key(name, key):
    assert ps.section_key(name) == key


def test_empty_task_variant_row_keeps_the_rotation_slot():
    rows = [
        {"variant": 2, "title": "Б", "text": "завдання Б", "_row": 2},
        {"variant": 1, "title": "А", "text": "завдання А", "_row": 3},
        {"variant": 3, "title": "", "text": "", "_row": 4},
    ]

    assert ps.build_task_order_variants(rows) == [[("А", "завдання А")], [("Б", "завдання Б")], []]


# --- номери документів ---------------------------------------------------------


def test_number_dicts_follow_the_chosen_month(sample):
    day, week, save = ps.build_number_dicts(sample["numbers"], 2, 2027)

    assert list(day)[:2] == ["31.01.2027", "01.02.2027"]
    assert list(day)[-1] == "28.02.2027"  # 29-31 у лютому 2027 немає
    assert day["01.02.2027"] == {"бат": "101", "брг": "1001", "general_br_bat": "100 від 01.11.2026"}
    assert len(week) == len(save) == 28


def test_previous_month_row_of_january_is_the_last_of_december():
    assert ps.date_key_for_day(sb.PREVIOUS_MONTH_DAY, 1, 2027) == "31.12.2026"
    assert ps.date_key_for_day(31, 4, 2027) is None


def test_day_labels_read_the_day_from_the_key_text():
    keys = ["31.10.2026", "01.11.2026", "31.11.2026", "05.12.2026", "ключ"]

    assert ps.day_labels(keys) == {"31.10.2026": sb.PREVIOUS_MONTH_DAY, "01.11.2026": 1, "31.11.2026": 31}


def test_day_labels_previous_row_is_only_the_last_day_of_the_previous_month():
    assert ps.day_labels(["30.10.2026", "01.11.2026", "02.11.2026"]) == {"01.11.2026": 1, "02.11.2026": 2}
    # Нічия (по ключу на місяць) - основний пізніший місяць.
    assert ps.day_labels(["31.10.2026", "01.11.2026"]) == {"31.10.2026": sb.PREVIOUS_MONTH_DAY, "01.11.2026": 1}


def test_write_number_fields_updates_only_the_given_fields(tmp_path, sample):
    path = _write(tmp_path, sample)
    day, _week, save = ps.build_number_dicts(sample["numbers"], 11, 2026)
    day["01.11.2026"]["брг"] = "7777"
    save["02.11.2026"]["бз_бат"] = ""

    save["01.12.2026"] = {"бз_бат": "9", "бз_брг": "9"}  # документ чужого місяця з папки

    missing = ps.write_number_fields(str(path), [
        (_DAY, "брг", day, ["31.10.2026", "01.11.2026"]),
        (_SAVE, "бз_бат", save, ["01.11.2026", "02.11.2026", "01.12.2026", "03.11.2026"]),
    ])

    assert missing == []  # 01.12.2026 - чужий місяць, рядка для нього й не шукаємо
    numbers = ps.read_settings(str(path))["numbers"]
    assert numbers[_DAY][1]["брг"] == "7777" and numbers[_DAY][1]["бат"] == "101"
    assert numbers[_SAVE][1]["бз_бат"] == "" and numbers[_SAVE][1]["бз_брг"] == "2001"


def test_numbers_workbook_round_trip(tmp_path):
    path = tmp_path / "НОМЕРИ ДОКУМЕНТІВ.xlsx"
    numbers = {
        _DAY: {"31.10.2026": {"бат": "1", "брг": "", "general_br_bat": ""}, "01.11.2026": {"бат": "2", "брг": "3", "general_br_bat": "4 від 01.11.2026"}},
        _WEEK: {"01.11.2026": {"бат": "4", "посилання_брг": "", "посилання_бат": ""}},
        _SAVE: {},
    }
    ps.write_numbers_workbook(str(path), numbers)

    loaded = ps.read_numbers_workbook(str(path), {name: list(value) + ["02.11.2026"] for name, value in numbers.items()})

    assert loaded == numbers


# --- помилки в книзі --------------------------------------------------------------


_RTGR_GROUPS = ("РТГр_100", "РТГр_170", "70_РТГр")


def test_group_without_rows_gives_empty_grounds_instead_of_stopping(tmp_path, sample):
    """Реальний випадок: РТГр розформували, з аркуша "Підстави" видалили всі
    рядки груп РТГр_100/РТГр_170/70_РТГр, а категорії РТГр у пунктах рапорту
    лишились на майбутнє - програма зупинялась з "немає групи підстав".
    Тепер підстава таких категорій просто порожня, решта - як була."""
    without_rtgr = dict(sample, references=[row for row in sample["references"] if row["group"] not in _RTGR_GROUPS])
    path = _write(tmp_path, without_rtgr)

    built = ps.build_constants(ps.read_settings(str(path)), _TODAY)

    categories = built.MONEY_REPORT_CATEGORIES
    assert categories["РТГр_100"]["РТГр"]["grounds"] == []
    assert categories[170]["РТГр_170"]["grounds"] == []
    assert categories[70]["70_РТГр"]["grounds"] == []
    assert len(categories[100]["general"]) == 3


def test_group_rows_added_back_later_are_picked_up(tmp_path, sample):
    """Статус РТГр з'явився знову - досить повернути рядки групи на аркуш
    "Підстави": пункти рапорту міняти не треба."""
    without_rtgr = dict(sample, references=[row for row in sample["references"] if row["group"] not in _RTGR_GROUPS])
    assert ps.build_constants(without_rtgr, _TODAY).MONEY_REPORT_CATEGORIES["РТГр_100"]["РТГр"]["grounds"] == []

    path = _write(tmp_path, sample)
    built = ps.build_constants(ps.read_settings(str(path)), _TODAY)

    grounds = built.MONEY_REPORT_CATEGORIES["РТГр_100"]["РТГр"]["grounds"]
    assert grounds
    assert [line for entry in grounds for line in entry["lines"]] == [
        line for row in sample["references"] if row["group"] == "РТГр_100" for line in row["lines"]
    ]


def test_group_names_are_matched_without_regard_to_case(tmp_path, sample):
    path = _write(tmp_path, sample)
    _edit_row(path, ps.POINTS_SHEET, {"Пункт": 100, "Категорія": ps.POINT_ROW_MARKER}, "Підстави", "жбд, бн")

    built = ps.build_constants(ps.read_settings(str(path)), _TODAY)

    assert len(built.MONEY_REPORT_CATEGORIES[100]["general"]) == 3


def test_duplicate_category_of_a_point_is_an_error(tmp_path, sample):
    path = _write(tmp_path, sample)
    row = _edit_row(path, ps.POINTS_SHEET, {"Пункт": 30, "Категорія": "РТГр_30"}, "Категорія", "ЖИТТЄДІЯЛЬНІСТЬ")

    with pytest.raises(sb.SettingsError, match=f"рядок {row}, колонка \"Категорія\": категорія 'ЖИТТЄДІЯЛЬНІСТЬ' уже є в пункті 30"):
        ps.build_constants(ps.read_settings(str(path)), _TODAY)


def test_reserved_category_name_is_an_error(tmp_path, sample):
    path = _write(tmp_path, sample)
    _edit_row(path, ps.POINTS_SHEET, {"Пункт": 30, "Категорія": "ЖИТТЄДІЯЛЬНІСТЬ"}, "Категорія", "general")

    with pytest.raises(sb.SettingsError, match="службова назва"):
        ps.build_constants(ps.read_settings(str(path)), _TODAY)


def test_duplicate_day_is_an_error(tmp_path, sample):
    path = _write(tmp_path, sample)
    first = _edit_row(path, ps.NUMBERS_SHEET, {"День": 1}, "День", 1)
    second = _edit_row(path, ps.NUMBERS_SHEET, {"День": 2}, "День", 1)

    with pytest.raises(sb.SettingsError, match=f'"Номери документів", рядок {second}, колонка "День": 1 уже є в рядку {first}'):
        ps.read_settings(str(path))


def test_duplicate_point_is_an_error(tmp_path, sample):
    path = _write(tmp_path, sample)
    _edit_row(path, ps.POINTS_SHEET, {"Пункт": 50, "Категорія": ps.POINT_ROW_MARKER}, "Пункт", 30)

    with pytest.raises(sb.SettingsError, match="пункт 30 уже є вище"):
        ps.build_constants(ps.read_settings(str(path)), _TODAY)


def test_task_variant_needs_both_title_and_text(tmp_path, sample):
    path = _write(tmp_path, sample)
    _edit_row(path, ps.TASK_VARIANTS_SHEET, {"Підрозділ": "Підрозділ 1 (оборона РОП «Приклад-1»)"}, "Завдання", None)

    with pytest.raises(sb.SettingsError, match="потрібні і підрозділ, і завдання"):
        ps.build_constants(ps.read_settings(str(path)), _TODAY)


def test_points_may_be_written_as_numbers_or_text(tmp_path, sample):
    path = _write(tmp_path, sample)
    sheet, headers, rows = _locate(load_workbook(path), ps.POINTS_SHEET, "Пункт")
    assert sheet.cell(row=rows[0], column=headers["Пункт"]).value == 30  # число, як у клітинці дати ОБЛІК.xlsx
    _edit_row(path, ps.POINTS_SHEET, {"Пункт": 30, "Категорія": ps.POINT_ROW_MARKER}, "Пункт", "30")

    assert list(ps.build_constants(ps.read_settings(str(path)), _TODAY).MONEY_REPORT_CATEGORIES)[0] == 30


# --- вигляд книги: аркуші пунктів, підстав і номерів -------------------------------------


def test_points_sheet_is_one_block_per_point(tmp_path, sample):
    """Пункт - рядок "весь пункт" з його загальними підставами, а під ним - його категорії."""
    sheet, headers, data_rows = _locate(load_workbook(_write(tmp_path, sample)), ps.POINTS_SHEET, "Пункт")
    rows = [
        (sheet.cell(row=row, column=headers["Пункт"]).value, sheet.cell(row=row, column=headers["Категорія"]).value,
         sheet.cell(row=row, column=headers["Підстави"]).value)
        for row in data_rows[:6]
    ]

    assert rows == [
        (30, ps.POINT_ROW_MARKER, "Бригада загальні"),
        (30, "ЖИТТЄДІЯЛЬНІСТЬ", "ЖИТТЄДІЯЛЬНІСТЬ"),
        (30, "РТГр_30", "РТГр"),
        (50, ps.POINT_ROW_MARKER, "ЖБД, БН"),  # як у 100 (рішення користувача 22.12.2026)
        (50, "ПУ", None),
        (100, ps.POINT_ROW_MARKER, "ЖБД, БН"),
    ]


def test_category_rows_may_leave_the_point_empty(tmp_path, sample):
    path = _write(tmp_path, sample)
    _edit_row(path, ps.POINTS_SHEET, {"Пункт": 30, "Категорія": "РТГр_30"}, "Пункт", None)
    _edit_row(path, ps.POINTS_SHEET, {"Пункт": 50, "Категорія": "ПУ"}, "Пункт", None)

    settings = ps.read_settings(str(path))

    assert _without_row_numbers(settings)["categories"] == sample["categories"]


def test_empty_category_is_a_point_row(tmp_path, sample):
    path = _write(tmp_path, sample)
    _edit_row(path, ps.POINTS_SHEET, {"Пункт": 30, "Категорія": ps.POINT_ROW_MARKER}, "Категорія", None)

    assert _without_row_numbers(ps.read_settings(str(path)))["points"] == sample["points"]


def test_category_flags_in_a_point_row_are_an_error(tmp_path, sample):
    """Прапорець у рядку "весь пункт" нічого б не змінив - краще сказати, ніж мовчки ігнорувати."""
    path = _write(tmp_path, sample)
    row = _edit_row(path, ps.POINTS_SHEET, {"Пункт": 30, "Категорія": ps.POINT_ROW_MARKER}, "Включати в рапорт", "Ні")

    with pytest.raises(sb.SettingsError, match=f'рядок {row}, колонка "Включати в рапорт": у рядку "весь пункт" ця колонка не діє'):
        ps.read_settings(str(path))


def test_empty_category_flags_take_their_defaults(tmp_path, sample):
    path = _write(tmp_path, sample)
    for header in ("Додати ЗАВДАННЯ", "Підстава обов'язкова", "За замовчуванням", "Генерувати БР", "Включати в рапорт"):
        _edit_row(path, ps.POINTS_SHEET, {"Пункт": 50, "Категорія": "ПУ"}, header, None)

    category = next(row for row in ps.read_settings(str(path))["categories"] if row["category"] == "ПУ")

    assert {key: category[key] for key in ("use_brs", "required_basis", "default", "generate_br", "include_to_report")} == {
        "use_brs": False, "required_basis": True, "default": False, "generate_br": True, "include_to_report": True,
    }


def test_references_are_split_into_tables_and_read_back_as_one_list(tmp_path, sample):
    workbook = load_workbook(_write(tmp_path, sample))

    def groups(table, column=None):
        sheet, headers, rows = _locate(workbook, table, "Початок")
        if column is None:
            return sum(1 for row in rows if sheet.cell(row=row, column=headers["Початок"]).value)
        return [sheet.cell(row=row, column=headers[column]).value for row in rows
                if sheet.cell(row=row, column=headers[column]).value]

    assert groups(ps.LOG_WAR_SHEET) == 2 and groups(ps.BN_SHEET) == 1
    assert groups(ps.HIGHER_REFERENCES_SHEET, "Група") == ["Бригада загальні", "ЖИТТЄДІЯЛЬНІСТЬ", "ЖИТТЄДІЯЛЬНІСТЬ", "РТГр"]
    assert groups(ps.OTHER_REFERENCES_SHEET, "Група") == ["РТГр_100", "ЗРАДН", "РТГр_170", "70_РТГр"]


def test_reference_rows_of_one_group_are_written_together():
    rows = [
        {"group": "А", "higher_hq": False, "start": "01.11.2026"},
        {"group": "Б", "higher_hq": False, "start": "02.11.2026"},
        {"group": "а", "higher_hq": False, "start": "03.11.2026"},
        {"group": "ЖБД", "higher_hq": True, "start": "04.11.2026"},
    ]

    by_sheet = ps.reference_sheet_rows(rows)

    assert [row["start"] for row in by_sheet[ps.OTHER_REFERENCES_SHEET]] == ["01.11.2026", "03.11.2026", "02.11.2026"]
    assert by_sheet[ps.HIGHER_REFERENCES_SHEET] == [rows[3]]  # ЖБД вищого штабу - не на аркуші ЖБД
    assert by_sheet[ps.LOG_WAR_SHEET] == []


def test_numbers_of_three_kinds_share_one_row_per_day(tmp_path, sample):
    sheet = load_workbook(_write(tmp_path, sample))[ps.NUMBERS_SHEET]
    headers = _headers(sheet)
    first_day = sb.FIRST_DATA_ROW + 1  # над ним - рядок "попередній"

    assert sheet.cell(row=sb.FIRST_DATA_ROW, column=1).value == sb.PREVIOUS_MONTH_DAY
    assert [sheet.cell(row=first_day, column=headers[header]).value
            for header in ("День", "БР бат №", "ЗАВДАННЯ бат №", "БЗ бат №")] == [1, 101, 100, 104]


def test_not_paid_exceptions_come_from_their_sheet(tmp_path, sample):
    path = _write(tmp_path, sample)
    workbook = sb.load_editable(str(path))
    sheet, headers, rows = _locate(workbook, ps.NOT_PAID_EXCEPTIONS_SHEET, "Статус невиплати")
    row = next(row for row in rows if sheet.cell(row=row, column=headers["Статус невиплати"]).value is None)
    sheet.cell(row=row, column=headers["Статус невиплати"]).value = "Задув."
    sheet.cell(row=row, column=headers["Не враховувати, якщо в місяці є"]).value = "РОЗП, Повер"
    sb.save_workbook(workbook, str(path))

    built = ps.build_constants(ps.read_settings(str(path)), _TODAY)

    assert built.NOT_PAID_IGNORED_WHEN_CONFIRMED_BY == {"СЗЧ": {"РОЗП"}, "Задув.": {"РОЗП", "Повер"}}


def _write_former_layout(path, settings, hidden=()):
    """Книга колишнього вигляду: кожна таблиця - на власному аркуші (назва
    аркуша - колишня назва таблиці), без смуг "■"; аркуші hidden - приховані.
    Таблиць аркуша "Вхід і вихід" тоді ще не було."""
    workbook = sb.new_workbook()
    ps._write_numbers_sheet(workbook, settings["numbers"])
    for table, section in ps._sections(settings).items():
        if table in (ps.ENTRY_EXIT_TEXTS_SHEET, ps.ENTRY_EXIT_PLACES_SHEET, ps.ENTRY_EXIT_STATUSES_SHEET):
            continue
        sheet_name = ps.LEGACY_SHEETS.get(table, table)
        if section.settings is not None:
            sheet = sb.write_settings_sheet(workbook, sheet_name, section.settings, section.values or {})
        else:
            sheet = sb.write_table(workbook, sheet_name, section.columns, section.rows, band_by=section.band_by)
        if sheet_name in hidden:
            sheet.sheet_state = "hidden"
    sb.save_workbook(workbook, str(path))


def test_workbook_without_not_paid_exceptions_gets_the_table(tmp_path, sample, capsys):
    """Книга, створена до появи таблиці "Винятки невиплати" (колись - словник у
    constants.py): діють початкові винятки, а книга переписується вже з цією
    таблицею."""
    path = tmp_path / sb.SETTINGS_FILE_NAME
    _write_former_layout(path, dict(sample, not_paid_exceptions=None))
    workbook = sb.load_editable(str(path))
    del workbook[ps.NOT_PAID_EXCEPTIONS_SHEET]
    sb.save_workbook(workbook, str(path))
    assert ps.read_settings(str(path))["not_paid_exceptions"] is None

    settings = ps.load_settings(str(path), None, str(tmp_path))

    assert "переведено на новий вигляд" in capsys.readouterr().out
    assert ps.build_constants(settings, _TODAY).NOT_PAID_IGNORED_WHEN_CONFIRMED_BY == {"СЗЧ": {"РОЗП"}}
    with sb.open_for_reading(str(path)) as workbook:
        assert sb.has_table(workbook, ps.POINTS_BOOK_SHEET, ps.NOT_PAID_EXCEPTIONS_SHEET)


def test_former_layout_is_read_and_rewritten_once_into_tables_on_few_sheets(tmp_path, sample, capsys):
    """Книга, де кожна таблиця мала власний аркуш (і рідкісні були приховані),
    читається так само, а load_settings один раз переписує її в теперішній
    вигляд - ті самі дані, копія колишньої лишається поруч."""
    path = tmp_path / sb.SETTINGS_FILE_NAME
    _write_former_layout(path, sample, hidden={ps.SECTION_TEXTS_SHEET, "Тексти рапорту", ps.TASK_TEXTS_SHEET})
    former = ps.read_settings(str(path))
    assert ps._layout_view(former) == ps._layout_view(sample)

    settings = ps.load_settings(str(path), None, str(tmp_path))

    assert "переведено на новий вигляд" in capsys.readouterr().out
    assert ps._layout_view(settings) == ps._layout_view(sample)
    assert vars(ps.build_constants(settings, _TODAY)) == vars(ps.build_constants(former, _TODAY))
    workbook = load_workbook(path)
    assert workbook.sheetnames == [sb.INSTRUCTIONS_SHEET, ps.NUMBERS_SHEET, *(sheet for sheet, *_rest in ps.BOOK_SHEETS)]
    backup = tmp_path / "НАЛАШТУВАННЯ (до оновлення).xlsx"
    assert len(load_workbook(backup).sheetnames) > 10  # колишня книга - аркуш на кожну таблицю

    ps.load_settings(str(path), None, str(tmp_path))  # уже в теперішньому вигляді - більше не переписується

    assert "новий вигляд" not in capsys.readouterr().out


def test_backup_of_an_earlier_upgrade_is_never_overwritten(tmp_path, sample):
    path = tmp_path / sb.SETTINGS_FILE_NAME
    _write_former_layout(path, sample)
    earlier = tmp_path / "НАЛАШТУВАННЯ (до оновлення).xlsx"
    earlier.write_bytes(b"earlier backup")

    ps.load_settings(str(path), None, str(tmp_path))

    assert earlier.read_bytes() == b"earlier backup"
    assert len(load_workbook(tmp_path / "НАЛАШТУВАННЯ (до оновлення 2).xlsx").sheetnames) > 7


def test_unreadable_rewrite_brings_the_former_workbook_back(tmp_path, sample, monkeypatch, capsys):
    path = tmp_path / sb.SETTINGS_FILE_NAME
    _write_former_layout(path, sample)
    former_bytes = path.read_bytes()
    real_read = ps.read_settings
    calls = []

    def read_settings(target):
        calls.append(target)
        if len(calls) == 2:  # книга, щойно переписана в новий вигляд
            raise sb.SettingsError("зіпсовано")
        return real_read(target)

    monkeypatch.setattr(ps, "read_settings", read_settings)

    settings = ps.load_settings(str(path), None, str(tmp_path))

    assert "колишню повернуто" in capsys.readouterr().out
    assert path.read_bytes() == former_bytes
    assert ps._layout_view(settings) == ps._layout_view(sample)


def test_approvals_come_from_their_sheet_in_order(tmp_path, sample):
    """Таблиця "Погодження рапорту": блок "ПОГОДЖЕНО:" на рядок, у порядку
    рядків; новий рядок у посаді (Alt+Enter) зберігається."""
    path = _write(tmp_path, sample)

    built = ps.build_constants(ps.read_settings(str(path)), _TODAY)

    assert built.REPORT_APPROVALS == [
        {"position": row["position"], "rank": row["rank"], "name": row["name"]} for row in sample["approvals"]
    ]
    assert "\n" in built.REPORT_APPROVALS[1]["position"]


def test_empty_approvals_table_means_no_approvals_page(tmp_path, sample):
    path = _write(tmp_path, dict(sample, approvals=[]))

    assert ps.build_constants(ps.read_settings(str(path)), _TODAY).REPORT_APPROVALS == []


def _without_approvals_sheet(path):
    """Книга теперішнього вигляду, записана ще до появи аркуша "Погодження"."""
    workbook = sb.load_editable(str(path))
    del workbook[ps.APPROVALS_BOOK_SHEET]
    sb.save_workbook(workbook, str(path))


def _instruction_links(path):
    workbook = load_workbook(path)
    return {cell.value: cell.hyperlink.location
            for row in workbook[sb.INSTRUCTIONS_SHEET].iter_rows() for cell in row if cell.hyperlink}


def test_workbook_without_approvals_sheet_gets_it_in_place_silently(tmp_path, sample, capsys):
    """Реальний випадок: аркуш "Погодження" з'явився пізніше за книгу
    користувача. Він дописується в наявну книгу на своє місце, мовчки й без
    копії "(до оновлення)"; решта книги та сама, посилання "Інструкції" -
    як у щойно записаній книзі."""
    book_dir = tmp_path / "book"
    book_dir.mkdir()
    path = _write(book_dir, dict(sample, approvals=[]))
    _without_approvals_sheet(path)
    before = ps.read_settings(str(path))
    assert before["approvals"] == []

    settings = ps.load_settings(str(path), None, str(book_dir))

    assert capsys.readouterr().out == ""
    assert os.listdir(book_dir) == [sb.SETTINGS_FILE_NAME]
    assert ps._layout_view(settings) == ps._layout_view(before)
    assert load_workbook(path).sheetnames == [sb.INSTRUCTIONS_SHEET, ps.NUMBERS_SHEET, *(sheet for sheet, *_rest in ps.BOOK_SHEETS)]
    fresh_dir = tmp_path / "fresh"
    fresh_dir.mkdir()
    assert _instruction_links(path) == _instruction_links(_write(fresh_dir, dict(sample, approvals=[])))

    ps.load_settings(str(path), None, str(book_dir))  # аркуш уже є - книга більше не змінюється

    assert os.listdir(book_dir) == [sb.SETTINGS_FILE_NAME]


def test_sheet_added_in_place_that_reads_back_differently_is_undone(tmp_path, sample, monkeypatch, capsys):
    path = _write(tmp_path, dict(sample, approvals=[]))
    _without_approvals_sheet(path)
    former_bytes = path.read_bytes()
    real_read = ps.read_settings
    calls = []

    def read_settings(target):
        calls.append(target)
        settings = real_read(target)
        return dict(settings, subdivisions=[]) if len(calls) == 2 else settings  # дописана книга "зіпсована"

    monkeypatch.setattr(ps, "read_settings", read_settings)

    ps.load_settings(str(path), None, str(tmp_path))

    assert "не додано" in capsys.readouterr().out
    assert path.read_bytes() == former_bytes
    assert os.listdir(tmp_path) == [sb.SETTINGS_FILE_NAME]


def _write_without_category_column(directory, settings, monkeypatch):
    """Книга, як її писала версія до колонки "Категорія в рапорті" таблиці "Підрозділи"."""
    with monkeypatch.context() as patch:
        patch.setattr(ps, "SUBDIVISION_COLUMNS", ps.SUBDIVISION_COLUMNS[:1])
        return _write(directory, settings)


def test_book_without_subdivision_category_column_gets_it_in_place_silently(tmp_path, monkeypatch, sample, capsys):
    """У стару книгу порожня колонка "Категорія в рапорті" дописується на
    місці - мовчки, без копії; далі категорію підрозділу задає лише книга."""
    path = _write_without_category_column(tmp_path, sample, monkeypatch)
    before = ps.read_settings(str(path))
    assert all(row["report_category"] == "" for row in before["subdivisions"])

    loaded = ps.load_settings(str(path), None, str(tmp_path))

    assert capsys.readouterr().out == ""
    assert os.listdir(tmp_path) == [sb.SETTINGS_FILE_NAME]
    assert ps._layout_view(loaded) == ps._layout_view(before)
    assert ps.build_constants(loaded, _TODAY).SUBDIVISION_REPORT_CATEGORIES == {}
    with sb.open_for_reading(str(path)) as workbook:
        assert ps._has_subdivision_category_column(workbook)

    _edit_row(path, ps.SUBDIVISIONS_SHEET, {"Підрозділ": "Підрозділ 2"}, "Категорія в рапорті", "МЕДИК")
    reloaded = ps.load_settings(str(path), None, str(tmp_path))
    assert ps.build_constants(reloaded, _TODAY).SUBDIVISION_REPORT_CATEGORIES == {"підрозділ2": "МЕДИК"}


def test_category_column_is_not_added_to_a_locked_book(tmp_path, sample, monkeypatch, capsys):
    path = _write_without_category_column(tmp_path, sample, monkeypatch)
    former_bytes = path.read_bytes()

    def locked(*args, **kwargs):
        raise sb.SettingsError("файл відкритий в Excel")

    monkeypatch.setattr(sb, "save_workbook", locked)
    settings = ps.load_settings(str(path), None, str(tmp_path))

    assert "не додано" in capsys.readouterr().out
    assert path.read_bytes() == former_bytes
    assert [row["name"] for row in settings["subdivisions"]] == [row["name"] for row in sample["subdivisions"]]


_KSP_KEYS = ("KSP_CITY", "KSP_COORDINATES")


def _write_without_ksp_rows(directory, settings, monkeypatch):
    """Книга, як її писала версія до рядків КСП у таблиці "Загальні" (тоді
    населений пункт і координати КСП питались у терміналі)."""
    with monkeypatch.context() as patch:
        patch.setattr(ps, "GENERAL_SETTINGS", tuple(s for s in ps.GENERAL_SETTINGS if s.key not in _KSP_KEYS))
        return _write(directory, settings)


def _without_ksp_values(settings):
    return dict(settings, general={key: value for key, value in settings["general"].items() if key not in _KSP_KEYS})


def _instruction_links_of(path):
    workbook = load_workbook(path)
    return {cell.value: cell.hyperlink.location
            for row in workbook[sb.INSTRUCTIONS_SHEET].iter_rows() for cell in row if cell.hyperlink}


def test_ksp_comes_from_the_general_table(tmp_path, sample):
    """Населений пункт і координати КСП - у книзі (колись - питання в терміналі)."""
    built = ps.build_constants(ps.read_settings(str(_write(tmp_path, sample))), _TODAY)

    assert (built.KSP_CITY, built.KSP_COORDINATES) == ("НАЗВА", "36T TT 12345 67890")


def test_book_without_ksp_rows_gets_them_in_place_silently(tmp_path, monkeypatch, sample, capsys):
    """У стару книгу порожні рядки «Населений пункт КСП» і «Координати КСП»
    дописуються в таблицю «Загальні» на місці - мовчки, без копії; таблиця
    «Підрозділи» під нею зсувається й читається як була, посилання
    «Інструкції» - як у щойно записаній книзі."""
    book_dir = tmp_path / "book"
    book_dir.mkdir()
    settings = _without_ksp_values(sample)
    path = _write_without_ksp_rows(book_dir, settings, monkeypatch)
    before = ps.read_settings(str(path))
    assert (before["general"]["KSP_CITY"], before["general"]["KSP_COORDINATES"]) == ("", "")

    loaded = ps.load_settings(str(path), None, str(book_dir))

    assert capsys.readouterr().out == ""
    assert os.listdir(book_dir) == [sb.SETTINGS_FILE_NAME]
    assert ps._layout_view(loaded) == ps._layout_view(before)
    with sb.open_for_reading(str(path)) as workbook:
        keys = sb.read_key_values(workbook, ps.GENERAL_BOOK_SHEET, section=ps.GENERAL_SHEET)
    assert list(keys)[-2:] == list(_KSP_KEYS)
    fresh_dir = tmp_path / "fresh"
    fresh_dir.mkdir()
    assert _instruction_links_of(path) == _instruction_links_of(_write(fresh_dir, settings))

    ps.load_settings(str(path), None, str(book_dir))  # рядки вже є - книга більше не змінюється
    assert os.listdir(book_dir) == [sb.SETTINGS_FILE_NAME]


def test_ksp_rows_are_not_added_to_a_locked_book(tmp_path, monkeypatch, sample, capsys):
    path = _write_without_ksp_rows(tmp_path, _without_ksp_values(sample), monkeypatch)
    former_bytes = path.read_bytes()

    def locked(*args, **kwargs):
        raise sb.SettingsError("файл відкритий в Excel")

    monkeypatch.setattr(sb, "save_workbook", locked)
    ps.load_settings(str(path), None, str(tmp_path))

    assert "не додано" in capsys.readouterr().out
    assert path.read_bytes() == former_bytes


def test_inserting_rows_moves_merges_heights_and_lists_below_too(tmp_path):
    """openpyxl.insert_rows зсуває лише клітинки - решта (об'єднання, висоти
    рядків, списки вибору, умовне форматування) має зсунутись разом із ними."""
    from openpyxl import Workbook
    from openpyxl.formatting.rule import CellIsRule
    from openpyxl.styles import PatternFill
    from openpyxl.worksheet.datavalidation import DataValidation

    workbook = Workbook()
    sheet = workbook.active
    sheet["A2"] = "вище"
    sheet["A5"] = "■ Наступна"
    sheet.merge_cells("A5:D5")
    sheet.row_dimensions[5].height = 24
    validation = DataValidation(type="list", formula1='"Так,Ні"')
    validation.add("B6:B9")
    sheet.add_data_validation(validation)
    sheet.conditional_formatting.add("C6:C9", CellIsRule(operator="equal", formula=['"Так"'],
                                                         fill=PatternFill("solid", start_color="D8F0D2")))

    sb.insert_sheet_rows(sheet, 3, 2)

    assert sheet["A2"].value == "вище" and sheet["A7"].value == "■ Наступна"
    assert {str(merged) for merged in sheet.merged_cells.ranges} == {"A7:D7"}
    assert sheet.row_dimensions[7].height == 24 and sheet.row_dimensions[5].height is None
    assert [str(dv.sqref) for dv in sheet.data_validations.dataValidation] == ["B8:B11"]
    assert [str(entry.sqref) for entry in sheet.conditional_formatting] == ["C8:C11"]
    path = tmp_path / "book.xlsx"
    workbook.save(path)
    assert load_workbook(path).active["A7"].value == "■ Наступна"


def test_few_sheets_with_several_tables_and_instructions_say_where_to_change_what(tmp_path, sample):
    workbook = load_workbook(_write(tmp_path, sample))
    instructions = workbook[sb.INSTRUCTIONS_SHEET]
    texts = [cell.value for row in instructions.iter_rows() for cell in row if cell.value]
    links = {cell.value: cell.hyperlink.location for row in instructions.iter_rows() for cell in row if cell.hyperlink}

    assert all(sheet.sheet_state == "visible" for sheet in workbook.worksheets)
    assert workbook.sheetnames == [sb.INSTRUCTIONS_SHEET, ps.NUMBERS_SHEET, *(sheet for sheet, *_rest in ps.BOOK_SHEETS)]
    # 9-й - "Вхід і вихід" (БР на переміщення особового складу), 10-й - "Позиції", 11-й - "Доведення"
    # (рішення користувача).
    assert len(workbook.sheetnames) <= 11
    assert sb.TASKS_HEADING in texts
    # Кожна таблиця - смуга "■ назва" на своєму аркуші, і посилання з
    # "Інструкції" веде саме на неї.
    for sheet_name, table in ps.BOOK_TABLES:
        if table is None:
            continue
        sheet = workbook[sheet_name]
        band_row = next(row for row in range(1, sheet.max_row + 1) if sheet.cell(row=row, column=1).value == sb.section_band_text(table))
        assert links[f"{sheet_name} > {table}"] == f"'{sheet_name}'!A{band_row}"
    assert ps.build_constants(ps.read_settings(str(tmp_path / sb.SETTINGS_FILE_NAME)), _TODAY).MONEY_REPORT_STATIC["REPORT_TITLE"]


def test_tables_of_one_sheet_share_its_columns_sensibly(tmp_path, sample):
    """Таблиці одного аркуша мають спільні колонки аркуша: колонки дат таблиць
    підстав - вузькі, бо в усіх таблицях на тих самих місцях."""
    workbook = load_workbook(_write(tmp_path, sample))
    sheet = workbook[ps.REFERENCES_BOOK_SHEET]

    for table in (ps.LOG_WAR_SHEET, ps.HIGHER_REFERENCES_SHEET, ps.CHANGES_SHEET):
        _sheet, headers, _rows = _locate(workbook, table, "Початок")
        assert (headers["Початок"], headers["Кінець"]) == (1, 2)
    assert sheet.column_dimensions["A"].width < 20 and sheet.column_dimensions["C"].width >= 70


# --- завантаження для constants.py -------------------------------------------------


def test_load_settings_without_workbook_or_data_json_explains_what_to_do(tmp_path):
    with pytest.raises(SystemExit, match="generate_sample.py"):
        ps.load_settings(str(tmp_path / sb.SETTINGS_FILE_NAME), str(tmp_path / "data.json"), str(tmp_path))


def test_load_settings_turns_a_workbook_error_into_a_readable_exit(tmp_path, sample, capsys):
    """Пояснення з кроками - червоним (людина читає тільки червоне), а
    SystemExit - лише з кодом 1, щоб Python не друкував той самий текст білим."""
    path = _write(tmp_path, sample)
    workbook = load_workbook(path)
    del workbook[ps.GENERAL_SHEET]
    workbook.save(path)

    with pytest.raises(SystemExit, match='У книзі налаштувань помилка:\n.*немає таблиці "Загальні"') as stopped:
        ps.load_settings(str(path), None, str(tmp_path))

    assert stopped.value.code == 1
    out = capsys.readouterr().out
    assert "\x1b[31mПОМИЛКА В НАЛАШТУВАННЯХ - програму зупинено." in out
    assert f"  1. Відкрийте {path} в Excel." in out


def test_build_constants_or_exit_names_the_problem(tmp_path, sample):
    broken = dict(sample, categories=[dict(sample["categories"][0], category="general", _row=2)])

    with pytest.raises(SystemExit, match="'general' - службова назва"):
        ps.build_constants_or_exit(broken, _TODAY)


# --- перенесення колишніх data.json + constants.py ----------------------------------------


_LEGACY_DATA = {
    "unit": {"SHORT_UNIT_BATTALION": "0 бат", "SHORT_UNIT_BRIGADE": "00 обрбр", "FULL_UNIT_BUT": "0 батальйону",
             "FULL_MILITARY_UNIT": "військової частини А0000", "RTGR_JBD_UNIT_REFERENCE": "РТГР"},
    "br_task_order": {"BR_TASK_SECTION_TEMPLATE": "{unit} утримує район", "TASK_ORDER_VARIANTS": [[["А", "завдання"]], []]},
    "company_sections": {
        "SEQUENCE": ["1 альфа", "2 альфа", "3 альфа"],
        "PARAGRAPH_MAP": {"1альфа": "текст 1", "3альфа": "текст 3", "гама, епсилон": "текст гама"},
        "PARAGRAPH_MAP_FOR_EXTRACT": {"1альфа": "витяг 1"},
    },
    "data_statik_report_for_get_additional_money": {
        "REPORT_TITLE": "РАПОРТ", "SECTIONS": {"30": "текст 30", "NOT_PAID": "не платити"}, "COMMANDER_SECTIONS": {"30": "мені 30"},
    },
}

# Стара версія constants.py: номери, підстави й категорії прямо в коді (як до книги).
_LEGACY_SOURCE = '''
import json, os
from datetime import datetime
with open(os.path.join("resources", "data.json"), encoding="utf-8") as f:
    _DATA = json.load(f)
SHORT_UNIT_BATTALION = _DATA["unit"]["SHORT_UNIT_BATTALION"]
_NOW = datetime.now().strftime("%d.%m.%Y")
NUMBER_OF_DOCUMENTS_BRS_EVERY_DAY = {
    "31.10.2026": {"бат": "1", "брг": "2"},
    "01.11.2026": {"бат": "3", "брг": "4", "general_br_bat": "5 від 01.11.2026"},
    "31.11.2026": {"бат": "9", "брг": "9", "general_br_bat": ""},
}
NUMBER_OF_DOCUMENTS_BRS_EVERY_WEEK = {"01.11.2026": {"бат": "5", "посилання_брг": "6 від 01.10.2026", "посилання_бат": ""}}
NUMBER_OF_DOCUMENTS_BRS_SAVE = {"01.11.2026": {"бз_бат": "7", "бз_брг": "8"}}
MONEY_REPORT_GENERAL_REFERENCES_LOG_WAR = [{"id": "JBD_1", "start": "01.10.2026", "end": _NOW, "lines": [f"ЖБД {SHORT_UNIT_BATTALION} №1"]}]
MONEY_REPORT_GENERAL_REFERENCES_BN = [{"id": "BN_1", "start": "01.10.2026", "end": "31.10.2026", "lines": ["БН №1"]}]
BR_HIGHT_UNIT = {"general": [{"start": "01.09.2026", "end": _NOW, "lines": ["ЖБД (Справа №2т)"]}],
                 "РТГр": [{"start": "01.09.2026", "end": _NOW, "lines": ["БН ТГр"]}]}
MONEY_REPORT_CHANGES_ORDER_REFERENCES = [{"id": "C_1", "start": "01.10.2026", "end": "31.10.2026", "lines": ["№1 від 07.11.2026"]}]
_FLAGS = {"use_brs": False, "use_brs_from_selected_folder": False, "exclude_general": [], "default": True,
          "generate_br": False, "include_to_report": True, "required_basis": True, "column_basis_from_tracking": None}
MONEY_REPORT_CATEGORIES = {
    30: {"general": BR_HIGHT_UNIT["general"], "РТГр": {**_FLAGS, "grounds": BR_HIGHT_UNIT["РТГр"]}},
    100: {"general": [*MONEY_REPORT_GENERAL_REFERENCES_LOG_WAR, *MONEY_REPORT_GENERAL_REFERENCES_BN],
          "БД(СЗ)": {**_FLAGS, "use_brs": True, "grounds": []}},
    "РТГр_100": {"РТГр": {**_FLAGS, "exclude_general": "all", "grounds": [{"start": "01.10.2026", "end": _NOW, "lines": ["БР ком РТГр"]}]}},
    "NOT_PAID": {"column_basis_from_tracking": "ПІДСТАВИ ДЛЯ НЕ ВИПЛАТИ", "СЗЧ": {**_FLAGS, "default": False, "grounds": []}},
}
COMMANDER_MONEY_REPORT_CATEGORIES = {30: {"general": [], "column_basis_from_tracking": None,
                                          "ЖИТТЄДІЯЛЬНІСТЬ": {**_FLAGS, "grounds": [], "column_basis_from_tracking": ("ПІДСТАВИ 10К",)}}}
HIGHER_COMMANDER_TITLE = "Командир батальйону"
COMMANDER_TITLE = "Начальник штабу"
SEQUENCE_HIGHER_COMMANDER = ["ЗКБ", "НШ-ЗКБ"]
'''


@pytest.fixture
def legacy_project(tmp_path):
    (tmp_path / "resources").mkdir()
    (tmp_path / "resources" / "data.json").write_text(json.dumps(_LEGACY_DATA, ensure_ascii=False), encoding="utf-8")
    return tmp_path


def test_legacy_settings_are_migrated_into_an_equivalent_workbook(legacy_project, capsys):
    settings_path = legacy_project / "resources" / sb.SETTINGS_FILE_NAME
    legacy_json = legacy_project / "resources" / "data.json"
    today = datetime.now().strftime("%d.%m.%Y")
    legacy = sm.load_legacy_constants(_LEGACY_SOURCE, str(legacy_project))

    assert sm.migrate_legacy_settings(str(settings_path), str(legacy_json), str(legacy_project), legacy_source=_LEGACY_SOURCE)

    # Книга збіглася з колишніми значеннями - data.json більше не потрібен.
    assert not legacy_json.exists()
    settings = ps.read_settings(str(settings_path))
    built = ps.build_constants(settings, today)
    assert built.MONEY_REPORT_GENERAL_REFERENCES_LOG_WAR == legacy["MONEY_REPORT_GENERAL_REFERENCES_LOG_WAR"]
    assert list(built.BR_HIGHT_UNIT.values()) == list(legacy["BR_HIGHT_UNIT"].values())
    assert built.MONEY_REPORT_CATEGORIES[30]["general"] == legacy["MONEY_REPORT_CATEGORIES"][30]["general"]
    assert built.MONEY_REPORT_CATEGORIES[100]["general"] == legacy["MONEY_REPORT_CATEGORIES"][100]["general"]
    assert built.MONEY_REPORT_CATEGORIES["РТГр_100"]["РТГр"] == {**legacy["MONEY_REPORT_CATEGORIES"]["РТГр_100"]["РТГр"]}
    assert built.MONEY_REPORT_CATEGORIES["NOT_PAID"]["column_basis_from_tracking"] == "ПІДСТАВИ ДЛЯ НЕ ВИПЛАТИ"
    assert built.COMMANDER_MONEY_REPORT_CATEGORIES[30]["ЖИТТЄДІЯЛЬНІСТЬ"]["column_basis_from_tracking"] == "ПІДСТАВИ 10К"
    assert (built.HIGHER_COMMANDER_TITLE, built.SEQUENCE_HIGHER_COMMANDER) == ("Командир батальйону", ["ЗКБ", "НШ-ЗКБ"])
    assert built.MONEY_REPORT_STATIC["REPORT_TITLE"] == "РАПОРТ"
    assert built.MONEY_REPORT_STATIC["SECTIONS"] == {"30": "текст 30", "NOT_PAID": "не платити"}
    assert built.MONEY_REPORT_STATIC["COMMANDER_SECTIONS"] == {"30": "мені 30"}
    assert built.TASK_ORDER_VARIANTS == [[("А", "завдання")], []]

    # Групи підстав: спільні списки - відомими групами, решта - нова група з назвою пункту.
    groups = list(dict.fromkeys(row["group"] for row in settings["references"]))
    assert groups == ["ЖБД", "БН", "Бригада загальні", "РТГр", "РТГр_100"]
    # Колишнє datetime.now() ("діє досі") - порожній кінець, а не сьогоднішня дата назавжди.
    assert [row["end"] for row in settings["references"]] == [None, "31.10.2026", None, None, None]

    day, week, save = ps.build_number_dicts(settings["numbers"], 11, 2026)
    assert day == {
        "31.10.2026": {"бат": "1", "брг": "2", "general_br_bat": ""},
        "01.11.2026": {"бат": "3", "брг": "4", "general_br_bat": "5 від 01.11.2026"},
    }
    assert settings["numbers"][_DAY][-1]["day"] == 31  # номер "31.11.2026" не загубився - лежить у рядку 31
    assert week == {"01.11.2026": {"бат": "5", "посилання_брг": "6 від 01.10.2026", "посилання_бат": ""}}
    assert save == {"01.11.2026": {"бз_бат": "7", "бз_брг": "8"}}
    assert "не все збіглося" not in capsys.readouterr().out


def test_migrated_subdivisions_keep_both_orders():
    """Реальний випадок: порядок абзаців БР (альфа, гама, бета) відрізняється від
    порядку рядка "КОМАНДИРУ ..." (альфа, бета, гама), а абзаци є й для тих,
    кого в переліку немає (каппа, "лямбда, сигма") - обидва порядки лишаються як були."""
    sections = {
        "SEQUENCE": ["альфа", "бета", "гама"],
        "PARAGRAPH_MAP": {"альфа": "а", "гама": "г", "бета": "б", "каппа": "к", "лямбда, сигма": "л"},
        "PARAGRAPH_MAP_FOR_EXTRACT": {"альфа": "а2", "гама": "г2"},
    }

    built = ps.build_constants({**_sample_module().settings_example(), "subdivisions": sm._subdivision_rows(sections),
                                "subdivision_texts": sm._subdivision_text_rows(sections)}, _TODAY)

    assert built.SEQUENCE == ["альфа", "бета", "гама"]
    assert list(built.PARAGRAPH_MAP.items()) == [("альфа", "а"), ("гама", "г"), ("бета", "б"), ("каппа", "к"), ("лямбда, сигма", "л")]
    assert built.PARAGRAPH_MAP_FOR_EXTRACT == {"альфа": "а2", "гама": "г2"}


def test_section_text_keys_follow_the_point_names():
    """Реальний випадок: пункт перейменували "100_РТГр" -> "РТГр_100" лише в
    constants.py, а текст у data.json лишився під старою назвою, і рапорт падав
    з KeyError. Перенесення записує текст під назвою пункту."""
    points = ["30", "РТГр_100", "NOT_PAID"]

    assert sm._section_texts_by_point({"30": "а", "100_РТГр": "б", "NOT_PAID": "в", "50": "г"}, points) == {
        "30": "а", "РТГр_100": "б", "NOT_PAID": "в", "50": "г",
    }
    # Під правильною назвою текст уже є - нічого не перезаписується.
    assert sm._section_texts_by_point({"100_РТГр": "старий", "РТГр_100": "новий"}, points) == {
        "100_РТГр": "старий", "РТГр_100": "новий",
    }


def test_migration_renames_a_section_text_to_its_point_and_still_removes_data_json(tmp_path, capsys):
    data = json.loads(json.dumps(_LEGACY_DATA, ensure_ascii=False))
    data["data_statik_report_for_get_additional_money"]["SECTIONS"]["100_РТГр"] = "текст РТГр"
    (tmp_path / "resources").mkdir()
    legacy_json = tmp_path / "resources" / "data.json"
    legacy_json.write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
    settings_path = tmp_path / "resources" / sb.SETTINGS_FILE_NAME

    assert sm.migrate_legacy_settings(str(settings_path), str(legacy_json), str(tmp_path), legacy_source=_LEGACY_SOURCE)

    built = ps.build_constants(ps.read_settings(str(settings_path)), _TODAY)
    assert built.MONEY_REPORT_STATIC["SECTIONS"]["РТГр_100"] == "текст РТГр"
    assert "100_РТГр" not in built.MONEY_REPORT_STATIC["SECTIONS"]
    assert 'Текст пункту "100_РТГр" перенесено як "РТГр_100"' in capsys.readouterr().out
    assert not legacy_json.exists()


def test_migrated_paragraph_takes_the_spelling_of_the_subdivision_list():
    rows = sm._subdivision_text_rows({"SEQUENCE": ["1 альфа"], "PARAGRAPH_MAP": {"1альфа": "один", "гама, епсилон": "г"}})

    assert [row["name"] for row in rows] == ["1 альфа", "гама, епсилон"]


def test_legacy_data_json_stays_when_the_workbook_differs(legacy_project, monkeypatch, capsys):
    """Якщо книга, прочитана назад, у чомусь не збіглася з колишніми значеннями,
    data.json лишається, а користувач бачить, які розділи перевірити."""
    legacy_json = legacy_project / "resources" / "data.json"
    real_build = sm.ps.build_constants

    def build_with_a_lost_reference(settings, today):
        built = real_build(settings, today)
        built.MONEY_REPORT_GENERAL_REFERENCES_BN = []
        return built

    monkeypatch.setattr(sm.ps, "build_constants", build_with_a_lost_reference)

    migrated = sm.migrate_legacy_settings(
        str(legacy_project / "resources" / sb.SETTINGS_FILE_NAME), str(legacy_json), str(legacy_project), legacy_source=_LEGACY_SOURCE,
    )

    assert migrated is False
    assert legacy_json.exists()
    assert "не все збіглося з колишніми: MONEY_REPORT_GENERAL_REFERENCES_BN" in capsys.readouterr().out


def _current_settings_modules():
    """Поточні utils.project_settings/utils.settings_migration: у спільній сесії
    кількох проєктів кореневий conftest.py вивантажує utils.* перед тестом, а
    load_settings імпортує settings_migration ліниво - патчити треба саме їх, а
    не модулі, імпортовані на початку цього файлу."""
    import utils.project_settings as current_ps
    import utils.settings_migration as current_sm

    return current_ps, current_sm


def test_migration_without_the_old_constants_explains_what_to_do(legacy_project, monkeypatch):
    current_ps, current_sm = _current_settings_modules()
    monkeypatch.setattr(current_sm, "find_legacy_constants_source", lambda _project_dir: None)

    with pytest.raises(SystemExit, match="не знайдено попередньої версії constants.py"):
        current_ps.load_settings(
            str(legacy_project / "resources" / sb.SETTINGS_FILE_NAME), str(legacy_project / "resources" / "data.json"),
            str(legacy_project),
        )
    assert not (legacy_project / "resources" / sb.SETTINGS_FILE_NAME).exists()


def test_load_settings_migrates_once_and_then_reads_the_workbook(legacy_project, monkeypatch, capsys):
    current_ps, current_sm = _current_settings_modules()
    monkeypatch.setattr(current_sm, "find_legacy_constants_source", lambda _project_dir: _LEGACY_SOURCE)
    settings_path = legacy_project / "resources" / sb.SETTINGS_FILE_NAME
    legacy_json = legacy_project / "resources" / "data.json"

    first = current_ps.load_settings(str(settings_path), str(legacy_json), str(legacy_project))
    assert "без втрат, data.json видалено" in capsys.readouterr().out
    assert not legacy_json.exists()

    second = current_ps.load_settings(str(settings_path), str(legacy_json), str(legacy_project))
    assert _without_row_numbers(second) == _without_row_numbers(first)


@pytest.mark.skipif(shutil.which("git") is None, reason="потрібен git")
def test_old_constants_are_found_in_git_history(tmp_path):
    def git(*args):
        subprocess.run(["git", "-c", "user.name=t", "-c", "user.email=t@t", "-C", str(tmp_path), *args], check=True, capture_output=True)

    git("init", "-q")
    (tmp_path / "constants.py").write_text("NUMBER_OF_DOCUMENTS_BRS_EVERY_DAY = {\n}\n", encoding="utf-8")
    git("add", "constants.py")
    git("commit", "-q", "-m", "old")
    (tmp_path / "constants.py").write_text("from utils import project_settings\n", encoding="utf-8")
    git("commit", "-q", "-am", "new")

    assert sm.find_legacy_constants_source(str(tmp_path)) == "NUMBER_OF_DOCUMENTS_BRS_EVERY_DAY = {\n}\n"


def _write_without_always_in_br(directory, settings, monkeypatch):
    """Книга, як її писала версія до таблиці "Завжди в БР" (аркуш "БР і ЗАВДАННЯ" без неї)."""
    former = tuple(
        (sheet, title, hint, color, tuple(table for table in tables if table != ps.ALWAYS_IN_BR_SHEET), frozen)
        for sheet, title, hint, color, tables, frozen in ps.BOOK_SHEETS
    )
    with monkeypatch.context() as patch:
        patch.setattr(ps, "BOOK_SHEETS", former)
        patch.setattr(ps, "BOOK_TABLES", tuple(item for item in ps.BOOK_TABLES if item[1] != ps.ALWAYS_IN_BR_SHEET))
        return _write(directory, settings)


def test_book_without_always_in_br_table_gets_it_in_place_silently(tmp_path, sample, monkeypatch, capsys):
    """Таблиця "Завжди в БР" з'явилась пізніше за книгу: аркуш "БР і ЗАВДАННЯ"
    переписується на місці з тими самими даними - мовчки й без копії "(до
    оновлення)" (рішення користувача: копій не треба)."""
    book_dir = tmp_path / "book"
    book_dir.mkdir()
    path = _write_without_always_in_br(book_dir, sample, monkeypatch)
    # З байтів: openpyxl, відкривши файл за шляхом, тримає його до збирання сміття.
    assert not sb.has_table(load_workbook(io.BytesIO(path.read_bytes())), *ps._where(ps.ALWAYS_IN_BR_SHEET))
    before = ps.read_settings(str(path))

    settings = ps.load_settings(str(path), None, str(book_dir))

    assert capsys.readouterr().out == ""
    assert os.listdir(book_dir) == [sb.SETTINGS_FILE_NAME]
    assert ps._layout_view(settings) == ps._layout_view(before)
    assert sb.has_table(load_workbook(path), *ps._where(ps.ALWAYS_IN_BR_SHEET))
    assert load_workbook(path).sheetnames == [sb.INSTRUCTIONS_SHEET, ps.NUMBERS_SHEET, *(sheet for sheet, *_rest in ps.BOOK_SHEETS)]
    fresh_dir = tmp_path / "fresh"
    fresh_dir.mkdir()
    assert _instruction_links(path) == _instruction_links(_write(fresh_dir, sample))
    stamp = path.read_bytes()

    ps.load_settings(str(path), None, str(book_dir))  # таблиця вже є - книга більше не змінюється

    assert path.read_bytes() == stamp


def test_own_table_on_the_sheet_is_never_lost_when_always_in_br_is_added(tmp_path, sample, monkeypatch, capsys):
    path = _write_without_always_in_br(tmp_path, sample, monkeypatch)
    workbook = sb.load_editable(str(path))
    sheet = workbook[ps.TASKS_BOOK_SHEET]
    sheet.cell(row=sheet.max_row + 3, column=1, value="■ Мої нотатки")
    sheet.cell(row=sheet.max_row + 1, column=1, value="власний запис")
    sb.save_workbook(workbook, str(path))
    former_bytes = path.read_bytes()

    # Як і для будь-якої іншої таблиці: невідома смуга - можливо, перейменована
    # таблиця, тож книга не переписується, а програма пояснює, що зробити.
    with pytest.raises(sb.SettingsStop, match="Мої нотатки"):
        ps.load_settings(str(path), None, str(tmp_path))

    assert path.read_bytes() == former_bytes
    assert os.listdir(tmp_path) == [sb.SETTINGS_FILE_NAME]


def test_always_in_br_list_reaches_constants(tmp_path, sample):
    path = _write(tmp_path, dict(sample, always_in_br=[{"pib": "ПЕРШИЙ Перший Першович"}, {"pib": "ДРУГИЙ Другий"}]))

    settings = ps.read_settings(str(path))

    assert ps.build_constants(settings, _TODAY).ALWAYS_IN_BR == ["ПЕРШИЙ Перший Першович", "ДРУГИЙ Другий"]


def test_book_without_recipients_table_gets_it_in_place_with_addressee(tmp_path, sample, monkeypatch, capsys):
    """Таблиця "Кому ставиться завдання" з'явилась пізніше: аркуш "Вхід і вихід"
    переписується на місці, мовчки й без копії; колишнє "Командиру
    {subdivision}" в абзацах - {addressee}, нові тексти - початкові."""
    former_texts = dict(ps.DEFAULT_ENTRY_EXIT_TEXTS)
    for key in ("EE_DIRECT_ENTRY_PARAGRAPH", "EE_DIRECT_EXIT_PARAGRAPH"):
        former_texts.pop(key)
    for key in ("EE_ENTRY_PARAGRAPH", "EE_EXIT_PARAGRAPH"):
        former_texts[key] = former_texts[key].replace("{addressee}", "Командиру {subdivision}")
    former = tuple(
        (sheet, title, hint, color, tuple(table for table in tables if table != ps.ENTRY_EXIT_RECIPIENTS_SHEET), frozen)
        for sheet, title, hint, color, tables, frozen in ps.BOOK_SHEETS
    )
    book_dir = tmp_path / "book"
    book_dir.mkdir()
    with monkeypatch.context() as patch:
        patch.setattr(ps, "BOOK_SHEETS", former)
        patch.setattr(ps, "BOOK_TABLES", tuple(item for item in ps.BOOK_TABLES if item[1] != ps.ENTRY_EXIT_RECIPIENTS_SHEET))
        patch.setattr(ps, "build_entry_exit_texts", lambda settings: dict(former_texts))
        path = _write(book_dir, dict(sample, entry_exit_recipients=[]))

    settings = ps.load_settings(str(path), None, str(book_dir))

    assert capsys.readouterr().out == ""
    assert os.listdir(book_dir) == [sb.SETTINGS_FILE_NAME]
    assert sb.has_table(load_workbook(path), *ps._where(ps.ENTRY_EXIT_RECIPIENTS_SHEET))
    written = ps.read_settings(str(path))["entry_exit_texts"]
    assert written["EE_ENTRY_PARAGRAPH"].startswith("{addressee} до {deadline}")
    assert written["EE_DIRECT_EXIT_PARAGRAPH"] == ps.DEFAULT_ENTRY_EXIT_TEXTS["EE_DIRECT_EXIT_PARAGRAPH"]
    assert settings["entry_exit_recipients"] == []


def test_sheet_of_a_book_open_for_reading_is_searched_for_tables_once(tmp_path, sample):
    """Аркуш переглядався десятки разів за запуск - пів секунди, коли книгу
    зберегла програма, а не Excel."""
    path, place = _write(tmp_path, sample), ps._where(ps.POSITIONS_SHEET)
    with sb.open_for_reading(str(path)) as workbook:
        sheet = sb.find_sheet(workbook, ps.POSITIONS_BOOK_SHEET)
        assert sb.has_table(workbook, *place) and sb._band_texts(sheet) is sb._band_texts(sheet)

    # У книзі, яку змінюють, таблиця шукається щоразу наново.
    workbook = sb.load_editable(str(path))
    sheet, _label, first_row, _last_row = sb.locate_table(workbook, *place)
    sheet.insert_rows(1)
    assert sb.locate_table(workbook, *place)[2] == first_row + 1


# --- позиції підрозділів ------------------------------------------------------


def _positions(*rows):
    return [{"subdivisions": subdivisions, "type": position_type, "name": name}
            for subdivisions, position_type, name in rows]


def _text(name, br_text, extract_text=None, row=7):
    return {"name": name, "br_text": br_text, "extract_text": br_text if extract_text is None else extract_text, "_row": row}


def test_positions_are_put_into_subdivision_texts_by_type():
    positions = _positions(
        (["Підрозділ 1", "Підрозділ 2"], "РОП", "ПЕРШИЙ"), (["Підрозділ 1"], "ВОП", "ДРУГИЙ"),
        (["Підрозділ 1"], "ВОП", "ТРЕТІЙ"), (["Підрозділ 1"], "ПВ", "ЧЕТВЕРТИЙ"), (["Підрозділ 1"], "ГБ", "П'ЯТИЙ"),
        (["Підрозділ 1"], "ВП", "ШОСТИЙ"), (["Підрозділ 2"], "ВОП", "СЬОМИЙ"),
    )
    texts = [
        _text("Підрозділ 1", "Утримувати {РОП} в смузі {battalion}, {вОп}, позиції: {ПВ}, {ГБ}, {ВП}; КСП {city}."),
        _text("Підрозділ 2, Підрозділ 3", "Обороняти {РОП} і {ВОП}.", row=8),
    ]

    _sequence, paragraphs, extracts = ps.build_company_sections([], texts, positions)

    assert paragraphs["підрозділ1"] == ("Утримувати РОП «ПЕРШИЙ» в смузі {battalion}, ВОП «ДРУГИЙ» та «ТРЕТІЙ», "
                                        "позиції: ПВ «ЧЕТВЕРТИЙ», ГБ «П'ЯТИЙ», ВП «ШОСТИЙ»; КСП {city}.")
    assert extracts["підрозділ1"] == paragraphs["підрозділ1"]
    assert paragraphs["підрозділ2, підрозділ3"] == "Обороняти РОП «ПЕРШИЙ» і ВОП «СЬОМИЙ»."


def test_position_placeholder_without_positions_stops_with_where_to_fix():
    positions = _positions((["Підрозділ 1"], "РОП", "ПЕРШИЙ"))

    with pytest.raises(sb.SettingsError, match="рядок 9.*Текст у БР.*РОП"):
        ps.build_company_sections([], [_text("Підрозділ 2", "Обороняти {РОП}.", row=9)], positions)
    # Типу ПВ у таблиці немає зовсім - невідомий напис (а не падіння програми).
    with pytest.raises(sb.SettingsError, match="невідомий напис {ПВ}"):
        ps.build_company_sections([], [_text("Підрозділ 1", "Обороняти {РОП}, {ПВ}.")], positions)


def test_texts_with_only_document_fields_are_unchanged():
    texts = [_text("Підрозділ 1", "КСП {unit} {city} ({coordinates}) у смузі {battalion}.")]

    _sequence, paragraphs, _extracts = ps.build_company_sections([], texts, [])

    assert paragraphs["підрозділ1"] == texts[0]["br_text"]


_FROM_START, _FROM_OCTOBER, _FROM_DECEMBER = ps.POSITION_NAME_HEADER, "Назва з 20.10.2026", "Назва з 12.12.2026"
_NEXT_NAMES = ps.NEXT_POSITION_NAMES_HEADER


def _named_positions(*rows):
    """constants.POSITIONS для позицій Підрозділу 1: (тип, {заголовок колонки: назва})."""
    return ps.build_positions({"positions": [
        {"subdivisions": ["Підрозділ 1"], "type": position_type, "names": names, "_row": row}
        for row, (position_type, names) in enumerate(rows, start=7)]})


@pytest.mark.parametrize("day, names", [
    (date(2026, 10, 19), "«ПЕРШИЙ»"),
    (date(2026, 10, 20), "«ПЕРШИЙ» та «ДРУГИЙ»"),  # дата в заголовку - перший день назв
    (date(2026, 12, 11), "«ПЕРШИЙ» та «ДРУГИЙ»"),
    (date(2026, 12, 12), "«ТРЕТІЙ» та «ЧЕТВЕРТИЙ»"),
])
def test_renamed_positions_are_named_by_the_day_of_the_document(day, names):
    """Рішення користувача 27.12.2026: перейменовані позиції стояли в документах за
    весь місяць, а мають бути лише з дня перейменування."""
    positions = _named_positions(
        ("ПВ", {_FROM_START: "ПЕРШИЙ", _FROM_OCTOBER: "", _FROM_DECEMBER: "ТРЕТІЙ"}),
        ("ПВ", {_FROM_START: "", _FROM_OCTOBER: "ДРУГИЙ", _FROM_DECEMBER: "ЧЕТВЕРТИЙ"}),
        ("ГБ", {_FROM_START: "П'ЯТИЙ", _FROM_OCTOBER: "П'ЯТИЙ", _FROM_DECEMBER: ""}))

    assert ps.expand_positions("Обороняти {ПВ}, {ГБ}; {назва ПВ} у смузі {battalion}.", "підрозділ1", positions, "текст",
                               day) == f"Обороняти ПВ {names}, ГБ «П'ЯТИЙ»; {names} у смузі {{battalion}}."
    assert ps.expand_task_positions("Вогонь у смузі {ПВ підрозділ 1} і {назва ГБ підрозділ 1}.", positions, "завдання",
                                    day) == f"Вогонь у смузі ПВ {names} і «П'ЯТИЙ»."


@pytest.mark.parametrize("names, expected", [
    # Порядок колонок у книзі не важить - важать їхні дати.
    ({_FROM_DECEMBER: "ДРУГИЙ", _NEXT_NAMES: "", _FROM_OCTOBER: "ПЕРШИЙ"},
     [("ПЕРШИЙ", date(2026, 10, 20), date(2026, 12, 11)), ("ДРУГИЙ", date(2026, 12, 12), None)]),
    # Порожня клітинка й повторена назва - та сама назва діє далі.
    ({_FROM_START: "ПЕРШИЙ", _FROM_OCTOBER: "", _FROM_DECEMBER: "ПЕРШИЙ"}, [("ПЕРШИЙ", None, None)]),
    # Позиція з'явилась пізніше; позицію зняли, а потім повернули.
    ({_FROM_OCTOBER: "", _FROM_DECEMBER: "ПЕРШИЙ"}, [("ПЕРШИЙ", date(2026, 12, 12), None)]),
    ({_FROM_OCTOBER: "ПЕРШИЙ", _FROM_DECEMBER: "ЗНЯТО", "Назва з 01.02.2027": "", "Назва з 01.03.2027": "ПЕРШИЙ"},
     [("ПЕРШИЙ", date(2026, 10, 20), date(2026, 12, 11)), ("ПЕРШИЙ", date(2027, 3, 1), None)]),
    ({_FROM_OCTOBER: "знята", _FROM_DECEMBER: "ПЕРШИЙ"}, [("ПЕРШИЙ", date(2026, 12, 12), None)]),
])
def test_one_row_of_names_gives_every_name_its_first_and_last_day(names, expected):
    positions = _named_positions(("ПВ", names))

    assert [(row["name"], row["start"], row["end"]) for row in positions] == expected
    assert {(tuple(row["subdivisions"]), row["type"]) for row in positions} == {(("Підрозділ 1",), "ПВ")}


@pytest.mark.parametrize("written, header", [
    ("Назва позиції", _FROM_START), ("Назва з дд.мм.рррр", _NEXT_NAMES), ("НАЗВА  З  ДД.ММ.РРРР ", _NEXT_NAMES),
    ("Назва з 12.12.2026", _FROM_DECEMBER), ("назва позиції з 12.12.26 р.", _FROM_DECEMBER),
    ("Назва (клуби) з 12.12.2026", _FROM_DECEMBER), ("Назва\n12.12.2026", _FROM_DECEMBER),
    # Замість заголовка вписано саму дату: Excel зберігає її як дату.
    (datetime(2026, 12, 12), _FROM_DECEMBER), ("з 12.12.2026", _FROM_DECEMBER), ("Назва з 1.2.2027", "Назва з 01.02.2027"),
    # Свої колонки користувача.
    ("Примітка", None), ("Координати на 12.12.2026", None), ("Підрозділ", None), (5, None),
])
def test_position_names_column_is_known_by_its_header(written, header):
    assert ps._position_names_header(written) == header


@pytest.mark.parametrize("written", [
    "Назва до 11.12.2026", "Назва включно до 11.12.2026", "Назва з 20.10.2026 по 11.12.2026", "Назва з 31.02.2027",
    "Назва з 12.12", "Назва з дд.мм.2027", "Назва англійською", "20.10.2026-11.12.2026",
])
def test_unclear_day_of_position_names_stops_instead_of_ignoring_them(written):
    with pytest.raises(sb.SettingsError, match=f'аркуш "Позиції".*колонка "{re.escape(written)}": не зрозуміло, з якого дня'):
        ps._position_names_header(written)


def test_day_without_a_valid_position_name_stops_instead_of_empty_text():
    positions = _named_positions(("ПВ", {_FROM_DECEMBER: "ПЕРШИЙ"}))

    for expand in (lambda day: ps.expand_positions("Обороняти {ПВ}.", "підрозділ1", positions, "текст", day),
                   lambda day: ps.expand_task_positions("Обороняти {ПВ Підрозділ 1}.", positions, "завдання", day)):
        assert expand(date(2026, 12, 12)) == "Обороняти ПВ «ПЕРШИЙ»."
        with pytest.raises(sb.SettingsError, match="немає назви, що діє 11.12.2026"):
            expand(date(2026, 12, 11))


def test_position_gaps_are_days_without_a_valid_name():
    positions = _named_positions(
        ("ПВ", {_FROM_START: "ПЕРШИЙ", "Назва з 11.12.2026": "ЗНЯТО", "Назва з 13.12.2026": "ДРУГИЙ"}),
        ("ГБ", {_FROM_START: "ТРЕТІЙ"}), ("ВОП", {"Назва з 01.01.2027": "ЧЕТВЕРТИЙ"}))  # ВОП у текстах немає
    days = [date(2026, 12, day) for day in range(9, 15)]
    missing = [date(2026, 12, 11), date(2026, 12, 12)]

    assert ps.position_gaps([("підрозділ1", "{ПВ}, {ГБ} у смузі {battalion}."), ("підрозділ2", None)], [], positions,
                            days) == {("ПВ", "Підрозділ 1"): missing}
    assert ps.position_gaps([], ["Допомога на {назва ПВ Підрозділ 1}.", "Без позицій."], positions, days) == {
        ("ПВ", "Підрозділ 1"): missing}
    assert ps.position_gaps([("підрозділ1", "{ПВ}")], [], positions, days[:2]) == {}


def test_position_names_reach_constants_and_texts_keep_placeholders(tmp_path, sample):
    built = ps.build_constants(ps.read_settings(str(_write(tmp_path, sample))), _TODAY)

    assert [(row["type"], row["name"], row["start"], row["end"]) for row in built.POSITIONS] == [
        ("РОП", "ПЕРШИЙ", None, None), ("ПВ", "ДРУГИЙ", None, date(2026, 11, 1)),
        ("ПВ", "ЧЕТВЕРТИЙ", date(2026, 11, 2), None), ("ГБ", "ТРЕТІЙ", None, None)]
    # Назви підставляються лише за датою документа (content/text_variants.py).
    assert "{РОП}" in built.PARAGRAPH_MAP["підрозділ1"] and "{ПВ}" in built.PARAGRAPH_MAP_FOR_EXTRACT["підрозділ1"]
    assert "{ПВ}" in built.PARAGRAPH_MAP_VARIANTS[2]["підрозділ1"]


def _positions_sheet(path):
    """(книга, аркуш "Позиції", {заголовок: колонка}, рядки даних) для змін у книзі path."""
    workbook = sb.load_editable(str(path))
    return (workbook, *_locate(workbook, ps.POSITIONS_SHEET, "Тип позиції"))


def test_one_position_is_one_row_with_names_from_old_to_new(tmp_path, sample):
    """Рішення користувача 27.12.2026: стара й нова назви окремими рядками - не
    видно, що це одна й та сама позиція."""
    names = {_FROM_DECEMBER: "ТРЕТІЙ", _FROM_OCTOBER: "ДРУГИЙ"}
    path = _write(tmp_path, dict(sample, positions=[
        {"subdivisions": ["Підрозділ 1", "Підрозділ 2"], "type": "ПВ", "names": names},
        {"subdivisions": ["Підрозділ 1"], "type": "РОП", "names": {**names, _FROM_DECEMBER: "ДРУГИЙ"}}]))

    _workbook, sheet, headers, rows = _positions_sheet(path)

    assert list(headers) == ["Підрозділ", "Тип позиції", _FROM_OCTOBER, _FROM_DECEMBER, _NEXT_NAMES]
    assert [[sheet.cell(row=row, column=column).value for column in headers.values()] for row in rows[:3]] == [
        ["Підрозділ 1, Підрозділ 2", "ПВ", "ДРУГИЙ", "ТРЕТІЙ", None], ["Підрозділ 1", "РОП", "ДРУГИЙ", "ДРУГИЙ", None],
        [None] * 5]
    # Повторена назва - сіра: видно, які позиції перейменовано.
    letter = sheet.cell(row=rows[0], column=headers[_FROM_DECEMBER]).column_letter
    [(cells, rule)] = [(str(item.sqref), rule) for item in sheet.conditional_formatting for rule in item.rules]
    assert cells.startswith(f"{letter}{rows[0]}:") and rule.formula[0].startswith(f'AND(LEFT({letter}${rows[0] - 1},5)="Назва"')
    # У новій таблиці - колонка назв без дати й вільна.
    empty = _write(tmp_path, dict(sample, positions=[]))
    assert list(_positions_sheet(empty)[2]) == ["Підрозділ", "Тип позиції", _FROM_START, _NEXT_NAMES]


def test_position_names_are_read_as_user_wrote_them(tmp_path, sample):
    """Дата - лише в заголовку (Excel зробив її справжньою датою), незмінена назва -
    об'єднана клітинка, своя колонка праворуч."""
    path = _write(tmp_path, sample)
    workbook, sheet, headers, rows = _positions_sheet(path)
    second, free = headers["Назва з 02.11.2026"], headers[_NEXT_NAMES]
    sheet.cell(row=rows[0] - 1, column=free).value = datetime(2026, 12, 12)
    sheet.cell(row=rows[0] - 1, column=free + 1).value = "Примітка"
    sheet.cell(row=rows[0], column=free + 1).value = "своє"
    sheet.merge_cells(start_row=rows[0], end_row=rows[0], start_column=second - 1, end_column=second)
    sheet.cell(row=rows[1], column=free).value = "П'ЯТИЙ"
    workbook.save(path)

    positions = ps.read_settings(str(path))["positions"]

    assert [row["names"] for row in positions] == [
        {_FROM_START: "ПЕРШИЙ", "Назва з 02.11.2026": "", _FROM_DECEMBER: ""},
        {_FROM_START: "ДРУГИЙ", "Назва з 02.11.2026": "ЧЕТВЕРТИЙ", _FROM_DECEMBER: "П'ЯТИЙ"},
        {_FROM_START: "ТРЕТІЙ", "Назва з 02.11.2026": "", _FROM_DECEMBER: ""}]


def _put(header=None, column="Назва з 02.11.2026", **cells):
    """Зміна аркуша "Позиції": новий заголовок колонки column і клітинки {"r0": ..., "r1": ...} під ним."""
    def change(sheet, headers, rows):
        if header is not None:
            sheet.cell(row=rows[0] - 1, column=headers[column]).value = header
        for row, value in cells.items():
            sheet.cell(row=rows[int(row[1:])], column=headers[column]).value = value
    return change


def _clear_names(sheet, headers, rows):
    for header, column in headers.items():
        if header.startswith("Назва"):
            sheet.cell(row=rows[1], column=column).value = None


@pytest.mark.parametrize("change, message", [
    (_put(column=_NEXT_NAMES, r1="П'ЯТИЙ"), r'рядок 8, колонка "Назва з дд.мм.рррр": назва є, а дати в заголовку немає'),
    (_put(header="Назва з 02.11.26", column=_NEXT_NAMES), r'колонка "Назва з 02.11.26": таких колонок дві'),
    (_put(header="Назва до 01.11.2026"), r'колонка "Назва до 01.11.2026": не зрозуміло, з якого дня'),
    (_put(r1="-"), r'рядок 8, колонка "Назва з 02.11.2026": «-» - не назва.*«ЗНЯТО»'),
    (_clear_names, r"рядок 8: у позиції немає жодної назви"),
    # Аркуш у вигляді, який був лише 27.12.2026 (окремий рядок на кожну назву).
    (_put(header="Діє до"), r'колонка "Діє до": тепер один рядок - одна позиція'),
])
def test_mistake_in_position_names_stops_with_where_to_fix(tmp_path, sample, change, message):
    path = _write(tmp_path, sample)
    workbook, sheet, headers, rows = _positions_sheet(path)
    assert rows[0] == 7
    change(sheet, headers, rows)
    workbook.save(path)

    with pytest.raises(sb.SettingsError, match=f'аркуш "Позиції".*{message}'):
        ps.read_settings(str(path))


def test_position_without_any_names_column_stops_with_what_to_add(tmp_path, sample):
    path = _write(tmp_path, sample)
    workbook, sheet, headers, rows = _positions_sheet(path)
    sheet.delete_cols(3, len(headers) - 2)
    workbook.save(path)

    with pytest.raises(sb.SettingsError, match='аркуш "Позиції".*немає колонки з назвами'):
        ps.read_settings(str(path))


def _write_with_single_names(directory, settings, monkeypatch):
    """Книга, як її писала версія, де в позиції була одна назва (без вільної
    колонки), - з нотаткою користувача одразу праворуч від таблиці."""
    def former_section(rows):
        return sb.Section(ps.POSITIONS_SHEET, ps._FORMER_POSITIONS_HINT + " Колишнє пояснення.",
                          (*ps.POSITION_COLUMNS, sb.Column("name", _FROM_START, width=40)),
                          [{**row, "name": row["names"][_FROM_START]} for row in rows])

    with monkeypatch.context() as patch:
        patch.setattr(ps, "_positions_section", former_section)
        path = _write(directory, settings)
    workbook, sheet, headers, rows = _positions_sheet(path)
    sheet.cell(row=rows[0], column=headers[_FROM_START] + 1).value = "Своя нотатка"
    workbook.save(path)
    return path


def test_book_always_has_a_free_column_for_the_next_names(tmp_path, sample, monkeypatch, capsys):
    path = _write_with_single_names(tmp_path, sample, monkeypatch)
    before = ps.read_settings(str(path))

    loaded = ps.load_settings(str(path), None, str(tmp_path))

    assert ps._layout_view(loaded) == ps._layout_view(before)
    workbook, sheet, headers, rows = _positions_sheet(path)
    assert list(headers) == ["Підрозділ", "Тип позиції", _FROM_START, _NEXT_NAMES]
    note = headers[_FROM_START] + 1  # нотатка не опинилась серед назв
    assert (sheet.cell(row=rows[0], column=note).value, headers[_NEXT_NAMES]) == ("Своя нотатка", note + 1)
    assert ps._table_hint(workbook, ps.POSITIONS_SHEET) == " ".join(ps.TABLE_HINTS[ps.POSITIONS_SHEET].split())
    saved = path.read_bytes()
    ps.load_settings(str(path), None, str(tmp_path))
    assert path.read_bytes() == saved  # другий запуск книгу вже не переписує

    # Позицію перейменували: колонку зайнято - поруч з'являється наступна вільна.
    sheet.cell(row=rows[0] - 1, column=headers[_NEXT_NAMES]).value = _FROM_DECEMBER
    sheet.cell(row=rows[1], column=headers[_NEXT_NAMES]).value = "П'ЯТИЙ"
    workbook.save(path)
    positions = ps.build_positions(ps.load_settings(str(path), None, str(tmp_path)))
    assert [(row["name"], row["start"], row["end"]) for row in positions] == [
        ("ПЕРШИЙ", None, None), ("ДРУГИЙ", None, date(2026, 12, 11)), ("П'ЯТИЙ", date(2026, 12, 12), None),
        ("ТРЕТІЙ", None, None)]
    assert list(_positions_sheet(path)[2]) == ["Підрозділ", "Тип позиції", _FROM_START, _FROM_DECEMBER, _NEXT_NAMES]
    assert capsys.readouterr().out == ""
    assert os.listdir(tmp_path) == [sb.SETTINGS_FILE_NAME]


def test_free_names_column_waits_while_book_is_open_in_excel(tmp_path, sample, monkeypatch, capsys):
    path = _write_with_single_names(tmp_path, sample, monkeypatch)
    (tmp_path / ("~$" + sb.SETTINGS_FILE_NAME)).write_bytes(b"lock")
    before = path.read_bytes()

    settings = ps.load_settings(str(path), None, str(tmp_path))

    assert path.read_bytes() == before
    assert capsys.readouterr().out == ""
    # До наступного запуску назви діють з самого початку, як і в старій книзі.
    assert {(row["start"], row["end"]) for row in ps.build_constants(settings, _TODAY).POSITIONS} == {(None, None)}


def test_former_all_positions_placeholder_is_split_by_type():
    """Колишній {позиції} ("решта позицій") - тепер написи за типами (рішення користувача)."""
    settings = {
        "positions": _positions((["Підрозділ 1"], "РОП", "ПЕРШИЙ"), (["Підрозділ 1"], "ПВ", "ДРУГИЙ"),
                                (["Підрозділ 1"], "ГБ", "ТРЕТІЙ"), (["Підрозділ 1"], "ПВ", "ЧЕТВЕРТИЙ")),
        "subdivision_texts": [_text("Підрозділ 1", "Утримувати {РОП}, позиції: {позиції}."),
                              _text("Підрозділ 2", "Без позицій: {позиції}.", row=8)],
    }

    converted, changed = ps.split_former_positions(settings)

    assert changed
    assert converted["subdivision_texts"][0]["br_text"] == "Утримувати {РОП}, позиції: {ПВ}, {ГБ}."
    assert converted["subdivision_texts"][1]["br_text"] == "Без позицій: {позиції}."  # пояснить build_company_sections
    # Рядок без позицій лишається як був, і книга не переписується щоразу наново.
    assert ps.split_former_positions(converted)[1] is False
    assert ps.split_former_positions({"positions": [], "subdivision_texts": [_text("Підрозділ 1", "Текст.")]})[1] is False


def test_book_with_former_all_positions_placeholder_is_updated_in_place_silently(tmp_path, sample, capsys):
    texts = [dict(row, br_text=row["br_text"].replace("{ПВ}, {ГБ}", "{позиції}"),
                  extract_text=row["extract_text"].replace("{ПВ}, {ГБ}", "{позиції}"))
             for row in sample["subdivision_texts"]]
    path = _write(tmp_path, dict(sample, subdivision_texts=texts))

    settings = ps.load_settings(str(path), None, str(tmp_path))

    assert capsys.readouterr().out == ""
    assert os.listdir(tmp_path) == [sb.SETTINGS_FILE_NAME]
    written = ps.read_settings(str(path))["subdivision_texts"]
    assert ps._layout_view(settings)["subdivision_texts"] == ps._layout_view(ps.read_settings(str(path)))["subdivision_texts"]
    assert "обороняти позиції: {ПВ}, {ГБ}," in written[0]["br_text"]


_FORMER_POINT_5_HEADING = ps.FORMER_ENTRY_EXIT_TEXTS["EE_LOG_POINT_5_HEADING"][0]


def _write_with_entry_exit_text(tmp_path, sample, key, text):
    return _write(tmp_path, dict(sample, entry_exit_texts={**sample["entry_exit_texts"], key: text}))


def test_former_point_5_heading_of_log_war_extract_is_updated_in_place_silently(tmp_path, sample, capsys):
    """Заголовок пункту 5 витягу з ЖБД "вхід вихід" - як у ЖБД (рішення
    користувача 25.12.2026): колишній початковий текст у книзі - новий, без копії
    й повідомлення."""
    path = _write_with_entry_exit_text(tmp_path, sample, "EE_LOG_POINT_5_HEADING", _FORMER_POINT_5_HEADING)

    settings = ps.load_settings(str(path), None, str(tmp_path))

    assert capsys.readouterr().out == ""
    assert os.listdir(tmp_path) == [sb.SETTINGS_FILE_NAME]
    new = ps.DEFAULT_ENTRY_EXIT_TEXTS["EE_LOG_POINT_5_HEADING"]
    assert new.startswith("5. Рішення командира військової частини ({battalion}) та бойові завдання")
    assert ps.read_settings(str(path))["entry_exit_texts"]["EE_LOG_POINT_5_HEADING"] == new
    assert settings["entry_exit_texts"]["EE_LOG_POINT_5_HEADING"] == new


def test_former_point_5_heading_waits_while_book_is_open_in_excel(tmp_path, sample, capsys):
    path = _write_with_entry_exit_text(tmp_path, sample, "EE_LOG_POINT_5_HEADING", _FORMER_POINT_5_HEADING)
    (tmp_path / ("~$" + sb.SETTINGS_FILE_NAME)).write_bytes(b"lock")
    before = path.read_bytes()

    settings = ps.load_settings(str(path), None, str(tmp_path))

    assert path.read_bytes() == before
    assert capsys.readouterr().out == ""
    # Документи вже з новим заголовком - книга оновиться при наступному запуску.
    assert ps.build_entry_exit_texts(settings)["EE_LOG_POINT_5_HEADING"] == \
        ps.DEFAULT_ENTRY_EXIT_TEXTS["EE_LOG_POINT_5_HEADING"]


def test_point_5_heading_edited_by_user_is_kept(tmp_path, sample):
    own = "5. Власний заголовок пункту ({battalion})."
    path = _write_with_entry_exit_text(tmp_path, sample, "EE_LOG_POINT_5_HEADING", own)
    before = path.read_bytes()

    settings = ps.load_settings(str(path), None, str(tmp_path))

    assert path.read_bytes() == before
    assert ps.build_entry_exit_texts(settings)["EE_LOG_POINT_5_HEADING"] == own


# --- варіанти абзаців ЩОДЕННА -------------------------------------------------------


def test_subdivision_text_variants_are_built_per_variant():
    """Колонка "Варіант": порожньо - 1; той самий підрозділ у різних варіантах - можна."""
    texts = [_text("Підрозділ 1", "Перший."), dict(_text("Підрозділ 2", "Другий.", row=8), variant=1),
             dict(_text("Підрозділ 1", "Перший, варіант 2.", "Перший, виконано.", row=9), variant=2)]

    variants = ps.build_company_section_variants(texts, [])

    assert variants == {
        1: ({"підрозділ1": "Перший.", "підрозділ2": "Другий."}, {"підрозділ1": "Перший.", "підрозділ2": "Другий."}),
        2: ({"підрозділ1": "Перший, варіант 2."}, {"підрозділ1": "Перший, виконано."}),
    }
    assert ps.build_company_sections([], texts, [])[1] == variants[1][0]


def test_same_subdivision_twice_in_one_variant_stops_with_where_to_fix():
    texts = [dict(_text("Підрозділ 1", "Перший.", row=7), variant=2),
             dict(_text("Підрозділ 1", "Ще раз.", row=9), variant=2)]

    with pytest.raises(sb.SettingsError, match="рядок 9.*у варіанті 2 уже є в рядку 7"):
        ps.build_company_section_variants(texts, [])


def test_sample_book_has_two_daily_variants(sample):
    constants = ps.build_constants(sample, _TODAY)

    assert sorted(constants.PARAGRAPH_MAP_VARIANTS) == [1, 2]
    assert constants.PARAGRAPH_MAP_VARIANTS[1] == constants.PARAGRAPH_MAP
    assert constants.PARAGRAPH_MAP_FOR_EXTRACT_VARIANTS[1] == constants.PARAGRAPH_MAP_FOR_EXTRACT
    assert set(constants.PARAGRAPH_MAP_VARIANTS[2]) < set(constants.PARAGRAPH_MAP)


def _write_without_variant_column(directory, settings, monkeypatch):
    """Книга, як її писала версія до колонки "Варіант" таблиці "Тексти підрозділів"."""
    only_first = dict(settings, subdivision_texts=[row for row in settings["subdivision_texts"] if ps.text_variant(row) == 1])
    with monkeypatch.context() as patch:
        patch.setattr(ps, "SUBDIVISION_TEXT_COLUMNS", tuple(c for c in ps.SUBDIVISION_TEXT_COLUMNS if c.key != "variant"))
        return _write(directory, only_first)


def test_book_without_text_variant_column_gets_it_in_place_silently(tmp_path, sample, monkeypatch, capsys):
    path = _write_without_variant_column(tmp_path, sample, monkeypatch)
    before = ps.read_settings(str(path))
    with sb.open_for_reading(str(path)) as workbook:
        assert not ps._has_subdivision_text_variant_column(workbook)

    loaded = ps.load_settings(str(path), None, str(tmp_path))

    assert capsys.readouterr().out == ""
    assert os.listdir(tmp_path) == [sb.SETTINGS_FILE_NAME]
    with sb.open_for_reading(str(path)) as workbook:
        assert ps._has_subdivision_text_variant_column(workbook)
    assert ps._layout_view(loaded) == ps._layout_view(before)
    assert {row["variant"] for row in ps.read_settings(str(path))["subdivision_texts"]} == {1}
    assert sorted(ps.build_constants(loaded, _TODAY).PARAGRAPH_MAP_VARIANTS) == [1]


def test_text_variant_column_waits_while_book_is_open_in_excel(tmp_path, sample, monkeypatch, capsys):
    path = _write_without_variant_column(tmp_path, sample, monkeypatch)
    (tmp_path / ("~$" + sb.SETTINGS_FILE_NAME)).write_bytes(b"lock")
    before = path.read_bytes()

    settings = ps.load_settings(str(path), None, str(tmp_path))

    assert path.read_bytes() == before
    assert capsys.readouterr().out == ""
    # До наступного запуску всі абзаци - варіант 1, як і в старій книзі.
    assert sorted(ps.build_constants(settings, _TODAY).PARAGRAPH_MAP_VARIANTS) == [1]


def test_book_without_positions_sheet_gets_it_in_place_silently(tmp_path, sample, monkeypatch, capsys):
    former = tuple(item for item in ps.BOOK_SHEETS if item[0] != ps.POSITIONS_BOOK_SHEET)
    book_dir = tmp_path / "book"
    book_dir.mkdir()
    plain_texts = [dict(row, br_text=re.sub(r"\{(РОП|ПВ|ГБ)\}", r"\1", row["br_text"]),
                        extract_text=re.sub(r"\{(РОП|ПВ|ГБ)\}", r"\1", row["extract_text"]))
                   for row in sample["subdivision_texts"]]
    with monkeypatch.context() as patch:
        patch.setattr(ps, "BOOK_SHEETS", former)
        patch.setattr(ps, "BOOK_TABLES", tuple(item for item in ps.BOOK_TABLES if item[1] != ps.POSITIONS_SHEET))
        path = _write(book_dir, dict(sample, positions=[], subdivision_texts=plain_texts))

    settings = ps.load_settings(str(path), None, str(book_dir))

    assert capsys.readouterr().out == ""
    assert os.listdir(book_dir) == [sb.SETTINGS_FILE_NAME]
    sheets = load_workbook(io.BytesIO(path.read_bytes())).sheetnames
    assert sheets == [sb.INSTRUCTIONS_SHEET, ps.NUMBERS_SHEET, *(sheet for sheet, *_rest in ps.BOOK_SHEETS)]
    assert settings["positions"] == []


# --- аркуш доведення й ліхтарик ---------------------------------------------


def test_acquaintance_people_and_lantern_reach_constants(tmp_path, sample):
    path = _write(tmp_path, sample)

    built = ps.build_constants(ps.read_settings(str(path)), _TODAY)

    assert [person["short"] for person in built.ACQUAINTANCE_PEOPLE] == ["ЗКБ", "Підрозділ 1", "Підрозділ 1"]
    assert built.ACQUAINTANCE_TEXTS["AQ_TITLE"] == "АРКУШ ДОВЕДЕННЯ"
    assert built.LANTERN_TEXTS["LANTERN_PERSON"] == "лейтенант Перший ПЕРШИЙ"
    assert built.LANTERN_TEXTS["LANTERN_COPY_1"] == "Прим. № 1: {battalion}"


def _write_with_tvo_dates(directory, settings, monkeypatch):
    """Книга, як її писала версія з колонками "ТВО з" і "ТВО по" (без колонки
    "ТВО" і без таблиці "Коли діє ТВО")."""
    former_columns = (*ps.ACQUAINTANCE_PEOPLE_COLUMNS[:4], *ps.FORMER_ACQUAINTANCE_PEOPLE_COLUMNS[-2:])
    former_sheets = tuple(
        (name, title, hint, color, tuple(table for table in tables if table != ps.TVO_SHEET), frozen)
        for name, title, hint, color, tables, frozen in ps.BOOK_SHEETS
    )
    people = [
        dict(settings["acquaintance_people"][0], tvo_from="01.12.2026", tvo_to="05.12.2026"),
        {"short": "Підрозділ 1", "position": "Командир підрозділу 1", "rank": "капітан", "pib": "ТРЕТІЙ Третій"},
        {"short": "Підрозділ 2", "position": "ТВО командира підрозділу 2", "rank": "лейтенант", "pib": "П'ЯТИЙ П'ятий"},
    ]
    with monkeypatch.context() as patch:
        patch.setattr(ps, "ACQUAINTANCE_PEOPLE_COLUMNS", former_columns)
        patch.setattr(ps, "BOOK_SHEETS", former_sheets)
        patch.setattr(ps, "BOOK_TABLES", tuple(item for item in ps.BOOK_TABLES if item[1] != ps.TVO_SHEET))
        return _write(directory, dict(settings, acquaintance_people=people, tvo_texts=None))


def test_book_with_tvo_dates_gets_tvo_column_in_place_silently(tmp_path, sample, monkeypatch, capsys):
    path = _write_with_tvo_dates(tmp_path, sample, monkeypatch)

    settings = ps.load_settings(str(path), None, str(tmp_path))

    assert capsys.readouterr().out == ""
    assert os.listdir(tmp_path) == [sb.SETTINGS_FILE_NAME]
    # Рядок з колишніми датами й посада "ТВО ..." - ТВО; решта - штатні.
    assert [(person["short"], person["tvo"]) for person in settings["acquaintance_people"]] == [
        ("ЗКБ", True), ("Підрозділ 1", None), ("Підрозділ 2", True)]
    with sb.open_for_reading(str(path)) as workbook:
        keys = sb.table_column_keys(workbook, ps.ACQUAINTANCE_BOOK_SHEET, ps.FORMER_ACQUAINTANCE_PEOPLE_COLUMNS,
                                    section=ps.ACQUAINTANCE_PEOPLE_SHEET)
        assert sb.has_table(workbook, ps.ACQUAINTANCE_BOOK_SHEET, ps.TVO_SHEET, None)
    assert keys == {"short", "position", "rank", "pib", "tvo"}
    built = ps.build_constants(settings, _TODAY)
    assert built.TVO_PRESENT_STATUSES == ["100", "70", "170", "30", "РВЗ"]
    assert [person["tvo"] for person in built.ACQUAINTANCE_PEOPLE] == [True, None, True]
    # Другий запуск книгу вже не переписує.
    before = path.read_bytes()
    ps.load_settings(str(path), None, str(tmp_path))
    assert path.read_bytes() == before


def test_tvo_column_is_not_added_to_a_locked_book_but_marks_hold(tmp_path, sample, monkeypatch, capsys):
    path = _write_with_tvo_dates(tmp_path, sample, monkeypatch)
    former_bytes = path.read_bytes()

    def locked(*args, **kwargs):
        raise OSError("файл відкритий в Excel")

    monkeypatch.setattr(ps, "add_sheets_in_place", locked)
    settings = ps.load_settings(str(path), None, str(tmp_path))

    assert "Колонку «ТВО»" in capsys.readouterr().out
    assert path.read_bytes() == former_bytes
    assert [person["tvo"] for person in settings["acquaintance_people"]] == [True, None, True]


def test_tvo_marks_and_statuses_reach_constants(tmp_path, sample):
    people = [dict(sample["acquaintance_people"][0], tvo=False), *sample["acquaintance_people"][1:]]
    path = _write(tmp_path, dict(sample, acquaintance_people=people, tvo_texts={"TVO_PRESENT_STATUSES": "100; 30 РВЗ"}))

    built = ps.build_constants(ps.read_settings(str(path)), _TODAY)

    assert [person["tvo"] for person in built.ACQUAINTANCE_PEOPLE] == [False, None, True]
    assert built.TVO_PRESENT_STATUSES == ["100", "30", "РВЗ"]


def _write_with_former_tvo_hint(directory, settings, monkeypatch):
    with monkeypatch.context() as patch:
        patch.setitem(ps.TABLE_HINTS, ps.ACQUAINTANCE_PEOPLE_SHEET, "Колишнє пояснення правила ТВО.")
        return _write(directory, settings)


def test_outdated_tvo_hint_is_refreshed_in_place_silently(tmp_path, sample, monkeypatch, capsys):
    path = _write_with_former_tvo_hint(tmp_path, sample, monkeypatch)

    settings = ps.load_settings(str(path), None, str(tmp_path))

    assert capsys.readouterr().out == ""
    assert os.listdir(tmp_path) == [sb.SETTINGS_FILE_NAME]
    with sb.open_for_reading(str(path)) as workbook:
        hint = ps._table_hint(workbook, ps.ACQUAINTANCE_PEOPLE_SHEET)
    assert hint == " ".join(ps.TABLE_HINTS[ps.ACQUAINTANCE_PEOPLE_SHEET].split())
    assert [person["pib"] for person in settings["acquaintance_people"]] == [
        person["pib"] for person in sample["acquaintance_people"]]


def test_outdated_tvo_hint_waits_while_book_is_open_in_excel(tmp_path, sample, monkeypatch, capsys):
    path = _write_with_former_tvo_hint(tmp_path, sample, monkeypatch)
    (tmp_path / ("~$" + sb.SETTINGS_FILE_NAME)).write_bytes(b"lock")
    before = path.read_bytes()

    ps.load_settings(str(path), None, str(tmp_path))

    assert path.read_bytes() == before
    assert capsys.readouterr().out == ""


def test_book_without_acquaintance_sheet_gets_it_in_place_silently(tmp_path, sample, monkeypatch, capsys):
    former = tuple(item for item in ps.BOOK_SHEETS if item[0] != ps.ACQUAINTANCE_BOOK_SHEET)
    tables = (ps.ACQUAINTANCE_PEOPLE_SHEET, ps.ACQUAINTANCE_TEXTS_SHEET, ps.LANTERN_SHEET)
    book_dir = tmp_path / "book"
    book_dir.mkdir()
    with monkeypatch.context() as patch:
        patch.setattr(ps, "BOOK_SHEETS", former)
        patch.setattr(ps, "BOOK_TABLES", tuple(item for item in ps.BOOK_TABLES if item[1] not in tables))
        path = _write(book_dir, dict(sample, acquaintance_people=[], acquaintance_texts=None, lantern_texts=None))

    settings = ps.load_settings(str(path), None, str(book_dir))

    assert capsys.readouterr().out == ""
    assert os.listdir(book_dir) == [sb.SETTINGS_FILE_NAME]
    sheets = load_workbook(io.BytesIO(path.read_bytes())).sheetnames
    assert sheets == [sb.INSTRUCTIONS_SHEET, ps.NUMBERS_SHEET, *(sheet for sheet, *_rest in ps.BOOK_SHEETS)]
    assert settings["acquaintance_people"] == []
    assert ps.build_lantern_texts(settings) == ps.DEFAULT_LANTERN_TEXTS


# --- правила виплат за наказом 260, що з'явились пізніше (22.12.2026) ----------


_COMMANDER_POINTS_ADDED_LATER = ["10_МЕД", "100_ВПБП", "100_ДТЛ", "100_СПЕЦКОНТИНГЕНТ"]


def _before_payment_rules(sample):
    """Налаштування в колишньому вигляді: ДТЛ - категорія пункту "100_ДТЛ", у
    рапорті командира немає пунктів лікування, спецконтингенту й арешту (і їхніх
    текстів), пункт 50 у жодному рапорті не друкується."""
    def point_of(row):
        return str(ps.point_key(row["point"]))

    categories = []
    for row in sample["categories"]:
        if point_of(row) == "100_ДТЛ":
            row = {**row, "category": "ДТЛ"}
        if point_of(row) == "50":
            row = {**row, "default": False, "include_to_report": False}
        categories.append(row)
    commander_categories = [
        {**row, "include_to_report": False} if point_of(row) == "50" else row
        for row in sample["commander_categories"]
        if point_of(row) not in _COMMANDER_POINTS_ADDED_LATER and "Арешт" not in row["category"]
    ]
    return {
        **sample,
        "points": [{**row, "general": []} if point_of(row) == "50" else row for row in sample["points"]],
        "categories": categories,
        "commander_points": [row for row in sample["commander_points"] if point_of(row) not in _COMMANDER_POINTS_ADDED_LATER],
        "commander_categories": commander_categories,
        "section_texts": [{**row, "commander": ""} if row["point"] in _COMMANDER_POINTS_ADDED_LATER else row
                          for row in sample["section_texts"]],
    }


def _categories_of(rows, point):
    return [row["category"] for row in rows if str(ps.point_key(row["point"])) == point]


def test_payment_rules_of_order_260_come_to_a_book_of_the_former_kind(sample):
    """Рішення користувача 22.12.2026: рапорт командира/ТВО - з пунктами
    лікування, спецконтингенту й арешту та їхніми текстами; пункт 50 - у
    рапорті (у рапорті на особовий склад - з ЖБД і БН, як 100). Зразок уже
    такий. Категорія ДТЛ лишається в пункті 100_ДТЛ."""
    former = _before_payment_rules(sample)

    updated, changes = ps.payment_rule_updates(former)

    assert len(changes) == 3
    assert _categories_of(updated["categories"], "10_МЕД") == ["МЕД"]
    assert _categories_of(updated["categories"], "100_ДТЛ") == ["ДТЛ"]
    assert _categories_of(updated["commander_categories"], "100_ДТЛ") == ["ДТЛ"]
    assert [str(ps.point_key(row["point"])) for row in updated["commander_points"]][-5:] == [
        *_COMMANDER_POINTS_ADDED_LATER, "NOT_PAID"]
    assert _categories_of(updated["commander_categories"], "100_СПЕЦКОНТИНГЕНТ") == \
        _categories_of(updated["categories"], "100_СПЕЦКОНТИНГЕНТ")
    assert "Арешт|арешт|арештований" in _categories_of(updated["commander_categories"], "NOT_PAID")
    for key in ("categories", "commander_categories"):
        command_post = next(row for row in updated[key] if row["point"] == "50")
        assert (command_post["default"], command_post["include_to_report"]) == (True, True)
    assert next(row for row in updated["points"] if row["point"] == "50")["general"] == ["ЖБД", "БН"]
    texts = {row["point"]: row["commander"] for row in updated["section_texts"]}
    assert all(texts[point].startswith("{amount} гривень") for point in _COMMANDER_POINTS_ADDED_LATER)
    built = ps.build_constants(updated, _TODAY)
    assert list(built.COMMANDER_MONEY_REPORT_CATEGORIES)[-5:] == [*_COMMANDER_POINTS_ADDED_LATER, "NOT_PAID"]
    # Удруге - нічого; зразок - уже в теперішньому вигляді.
    assert ps.payment_rule_updates(updated) == (updated, [])
    assert ps.payment_rule_updates(sample) == (sample, [])


def test_payment_rules_keep_the_users_later_choice(sample):
    """Змінюється лише колишній вигляд: свій текст пункту командира лишається, а
    в оновленій книзі пункт 50, вимкнений згодом, і видалений пункт рапорту
    командира так і лишаються - щоразу дописується лише порожній текст пункту
    рапорту командира (без нього цей рапорт зупиняється)."""
    former = _before_payment_rules(sample)
    former["section_texts"] = [{**row, "commander": "Свій текст {amount}"} if row["point"] == "100_ДТЛ" else row
                               for row in former["section_texts"]]

    updated, _changes = ps.payment_rule_updates(former)

    assert {row["point"]: row["commander"] for row in updated["section_texts"]}["100_ДТЛ"] == "Свій текст {amount}"

    def point_of(row):
        return str(ps.point_key(row["point"]))

    later = {
        **updated,
        "categories": [{**row, "include_to_report": False} if point_of(row) == "50" else row
                       for row in updated["categories"]],
        "commander_points": [row for row in updated["commander_points"] if point_of(row) != "100_СПЕЦКОНТИНГЕНТ"],
        "commander_categories": [{**row, "include_to_report": False} if point_of(row) == "50" else row
                                 for row in updated["commander_categories"] if point_of(row) != "100_СПЕЦКОНТИНГЕНТ"],
    }
    assert ps.payment_rule_updates(later) == (later, [])
    without_text = {**later, "section_texts": [{**row, "commander": None} if row["point"] == "100_ДТЛ" else row
                                               for row in later["section_texts"]]}
    refilled, changes = ps.payment_rule_updates(without_text)
    assert changes == ["тексти рапорту командира: 100_ДТЛ"]
    assert {row["point"]: row["commander"] for row in refilled["section_texts"]}["100_ДТЛ"].startswith(
        "{amount} гривень")


def test_book_of_the_former_kind_gets_payment_rules_in_place_silently(tmp_path, sample, capsys):
    path = _write(tmp_path, _before_payment_rules(sample))

    settings = ps.load_settings(str(path), None, str(tmp_path))

    assert capsys.readouterr().out == ""
    assert os.listdir(tmp_path) == [sb.SETTINGS_FILE_NAME]
    assert _without_row_numbers(ps.read_settings(str(path))) == _without_row_numbers(settings)
    assert _categories_of(settings["categories"], "100_ДТЛ") == ["ДТЛ"]
    assert ps.payment_rule_updates(settings)[1] == []
    # Другий запуск книгу вже не переписує.
    before = path.read_bytes()
    ps.load_settings(str(path), None, str(tmp_path))
    assert path.read_bytes() == before


def test_program_does_not_move_dtl_out_of_100_dtl(tmp_path, sample, capsys):
    """РЕГРЕСІЯ (31.12.2026): книгу, де "ДТЛ" стоїть у пункті 100_ДТЛ,
    програма вважала давньою й переносила ДТЛ у 10_МЕД."""
    path = _write(tmp_path, sample)
    before = path.read_bytes()

    settings = ps.load_settings(str(path), None, str(tmp_path))

    assert path.read_bytes() == before
    assert capsys.readouterr().out == ""
    for key in ("categories", "commander_categories"):
        assert _categories_of(settings[key], "100_ДТЛ") == ["100_ДТЛ|ДТЛ"]
        assert _categories_of(settings[key], "10_МЕД") == ["МЕД"]


def test_locked_book_gets_payment_rules_only_in_memory(tmp_path, sample, monkeypatch, capsys):
    """Книга відкрита в Excel - цього разу правила лише в пам'яті, книга - як
    була."""
    path = _write(tmp_path, _before_payment_rules(sample))
    former_bytes = path.read_bytes()

    def locked(*args, **kwargs):
        raise OSError("файл відкритий в Excel")

    monkeypatch.setattr(ps.sb, "save_workbook", locked)
    settings = ps.load_settings(str(path), None, str(tmp_path))

    assert "Правила виплат" in capsys.readouterr().out
    assert path.read_bytes() == former_bytes
    assert "100_СПЕЦКОНТИНГЕНТ" in [str(ps.point_key(row["point"])) for row in settings["commander_points"]]


def test_weekly_tasks_take_position_names_from_positions_table():
    """Регресія: у ЗАВДАННЯ і витязі з ЖБД лишались старі назви РОП після зміни таблиці «Позиції»."""
    positions = _positions((["1 рмп", "Підрозділ 9"], "РОП", "ПЕРША"), (["2 рмп", "Підрозділ 9"], "РОП", "ДРУГА"),
                           (["2 рмп"], "ВОП", "ТРЕТЯ"), (["2 рмп"], "ВОП", "ЧЕТВЕРТА"))
    rows = [{"variant": 1, "title": "2 рмп (оборона {РОП 2 рмп})", "_row": 7,
             "text": "Обороняти {РОП 2 рмп}, {воп 2рмп}, допомагати на {РОП 1 рмп}."}]

    assert ps.build_task_order_variants(rows, positions) == [[
        ("2 рмп (оборона РОП «ДРУГА»)", "Обороняти РОП «ДРУГА», ВОП «ТРЕТЯ» та «ЧЕТВЕРТА», допомагати на РОП «ПЕРША».")]]


@pytest.mark.parametrize("name", ["{РОП}", "{РОП 5 рмп}", "{ВП 1 рмп}"])
def test_unknown_position_in_weekly_task_stops_with_where_to_fix(name):
    rows = [{"variant": 1, "title": "1 рмп", "text": f"Обороняти {name}.", "_row": 9}]

    with pytest.raises(sb.SettingsError, match="рядок 9.*Завдання.*Позиції"):
        ps.build_task_order_variants(rows, _positions((["1 рмп"], "РОП", "ПЕРША")))


def test_name_only_placeholder_gives_position_name_without_type():
    positions = _positions((["Підрозділ 1"], "Вогнева позиція", "ПЕРША"), (["Підрозділ 1"], "Лісосмуга", "ДРУГА"))
    rows = [{"variant": 1, "title": "Підрозділ 2", "_row": 7,
             "text": "Вогонь вогневою позицією {назва Вогнева позиція Підрозділ 1} в районі лісосмуги {назва лісосмуга Підрозділ 1}."}]

    assert ps.build_task_order_variants(rows, positions)[0][0][1] == (
        "Вогонь вогневою позицією «ПЕРША» в районі лісосмуги «ДРУГА».")
    paragraphs = ps.build_company_sections([], [_text("Підрозділ 1", "Міномет {назва Вогнева позиція}, {Лісосмуга}.")], positions)[1]
    assert paragraphs["підрозділ1"] == "Міномет «ПЕРША», Лісосмуга «ДРУГА»."
