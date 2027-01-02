import json
import sys
from pathlib import Path

import pytest
from openpyxl import load_workbook

sys.path.append(str(Path(__file__).resolve().parent.parent))

from utils import settings_book as sb

# Вигадані назви - у тестах ніколи не пишемо реальних.
UNIT = {
    "PERSONEL_LIST_SHEET_NAME": "Особовий склад",
    "COMMANDER_TITLE": "Командир батальйону військової частини А0000",
    "CHIEF_OF_STAFF_TITLE": "Начальник штабу\nвійськової частини А0000",
    "UNIT_BRIGADE": "99 обрбр",
    "BRIGADE_UPPERCASE_VARIANTS": ["99 ОБрБР"],
    "UNIT_BATTALION": "9 бат",
    "UNIT_COMPANY_ONE": "альфа 1", "UNIT_COMPANY_TWO": "альфа 2", "UNIT_COMPANY_DSHR": "бета",
    "UNIT_COMPANY_RVP": "гамма", "UNIT_COMPANY_ARTILLERY": "дельта", "UNIT_COMPANY_UAV": "омега",
    "UNIT_COMPANY_UGV": "сигма", "UNIT_COMPANY_RECONNAISSANCE": "каппа", "UNIT_COMPANY_ISV": "лямбда",
    "UNIT_COMPANY_COMMUNICATION": "тета", "UNIT_COMPANY_EQUIPMENT_SUPPORT_PLATOON": "ета",
    "UNIT_COMPANY_SUPPORT_PLATOON": "дзета", "UNIT_COMPANY_INFIRMARY": "іота",
}
REPORT = {
    "location_command_post": {"city": "ПРИКЛАДНЕ", "coordinates": "37U AA 00000 00000"},
    "paragraph_one": "№1 від 01.01.2026",
    "paragraph_two": [["альфа 1 утримує рубіж", ["альфа 1"]], ["", []], ["бета в резерві", []]],
    "paragraph_seven": ["Потреба в поповненні"],
}


def _write_json(path, content):
    path.write_text(json.dumps(content, ensure_ascii=False), encoding="utf-8")


def _book(tmp_path):
    return str(tmp_path / sb.SETTINGS_FILE_NAME)


# -------------------------
# Створення книги з файлів попередньої версії
# -------------------------
def test_book_created_from_separate_legacy_files(tmp_path):
    _write_json(tmp_path / "data.json", REPORT)
    _write_json(tmp_path / "unit.json", UNIT)
    _write_json(tmp_path / "ambiguous_callsign_overrides.json",
                {"_comment": "опис", "Екіпаж1|Сокіл": "ПЕРШИЙ Перший Перший"})
    _write_json(tmp_path / "bk_synonym_crew_overrides.json", {"екіпаж1|осколок": "ЗБ-1", "екіпаж2|фугас": None})

    data, message = sb.load_settings(_book(tmp_path), str(tmp_path))

    assert "data.json" in message and "unit.json" in message
    assert data["unit"]["UNIT_COMPANY_UAV"] == "омега"
    assert data["callsign_overrides"] == {("екіпаж1", "сокіл"): "ПЕРШИЙ Перший Перший"}
    assert data["bk_overrides"] == {("екіпаж1", "осколок"): "ЗБ-1", ("екіпаж2", "фугас"): None}

    back, outdated = sb.read_settings(_book(tmp_path))
    assert not outdated
    assert back["unit"] == data["unit"]
    assert back["callsign_overrides"] == data["callsign_overrides"]
    assert back["bk_overrides"] == data["bk_overrides"]
    assert back["report"]["paragraph_two"] == REPORT["paragraph_two"]
    assert back["report"]["paragraph_seven"] == REPORT["paragraph_seven"]
    assert back["report"]["paragraph_one"] == REPORT["paragraph_one"]
    assert back["report"]["location_command_post"]["city"] == "ПРИКЛАДНЕ"


def test_book_created_from_merged_data_json(tmp_path):
    _write_json(tmp_path / "data.json", {**REPORT, "unit": UNIT,
                                         "ambiguous_callsign_overrides": {"екіпаж|позивний": "ДРУГИЙ Другий Другий"},
                                         "bk_synonym_crew_overrides": {}})

    data, _ = sb.load_settings(_book(tmp_path), str(tmp_path))

    assert data["unit"]["UNIT_BATTALION"] == "9 бат"
    assert data["callsign_overrides"] == {("екіпаж", "позивний"): "ДРУГИЙ Другий Другий"}


def test_book_created_with_fictional_defaults_without_legacy_files(tmp_path):
    data, message = sb.load_settings(_book(tmp_path), str(tmp_path))

    assert "вигаданими" in message
    assert data == sb.default_settings()
    assert sb.read_settings(_book(tmp_path))[0] == data


def test_existing_book_is_read_without_rewriting(tmp_path):
    sb.write_settings(_book(tmp_path), sb.default_settings())
    assert sb.load_settings(_book(tmp_path), str(tmp_path)) == (sb.default_settings(), "")


# -------------------------
# Значення клітинок
# -------------------------
def test_line_break_in_title_is_kept(tmp_path):
    data = sb.default_settings()
    data["unit"].update(UNIT)
    sb.write_settings(_book(tmp_path), data)

    assert sb.read_settings(_book(tmp_path))[0]["unit"]["CHIEF_OF_STAFF_TITLE"] == UNIT["CHIEF_OF_STAFF_TITLE"]


def test_special_words_mean_empty_values(tmp_path):
    sb.write_settings(_book(tmp_path), sb.default_settings())
    sheet_values = _general_values(_book(tmp_path))

    assert sheet_values["unit.UAV_REPORT_LABEL"] == sb.AUTO
    assert sheet_values["unit.BK_UAV_FILE_NAME"] == sb.AUTO
    assert sheet_values["unit.ATTACHED_UNITS"] == sb.NONE_WORD
    unit = sb.read_settings(_book(tmp_path))[0]["unit"]
    assert unit["UAV_REPORT_LABEL"] == "" and unit["BK_UAV_FILE_NAME"] == "" and unit["ATTACHED_UNITS"] == []


def test_lines_value_split_by_line_breaks(tmp_path):
    data = sb.default_settings()
    data["unit"]["ATTACHED_UNITS"] = ["перший", "другий"]
    sb.write_settings(_book(tmp_path), data)

    assert sb.read_settings(_book(tmp_path))[0]["unit"]["ATTACHED_UNITS"] == ["перший", "другий"]


def test_renaming_subdivision_is_one_cell(tmp_path):
    sb.write_settings(_book(tmp_path), sb.default_settings())
    _set_general_value(_book(tmp_path), "unit.UNIT_COMPANY_UAV", "нова назва")

    assert sb.read_settings(_book(tmp_path))[0]["unit"]["UNIT_COMPANY_UAV"] == "нова назва"


def test_empty_required_value_is_reported_with_place(tmp_path):
    sb.write_settings(_book(tmp_path), sb.default_settings())
    _set_general_value(_book(tmp_path), "unit.UNIT_BRIGADE", None)

    with pytest.raises(sb.SettingsError, match="Бригада.*не заповнене"):
        sb.read_settings(_book(tmp_path))


def test_incomplete_override_row_is_reported(tmp_path):
    sb.write_settings(_book(tmp_path), sb.default_settings())
    workbook = load_workbook(_book(tmp_path))
    workbook[sb.SHEET_CALLSIGNS].cell(4, 1, "екіпаж")
    workbook.save(_book(tmp_path))

    with pytest.raises(sb.SettingsError, match="Позивні.*рядок 4"):
        sb.read_settings(_book(tmp_path))


def test_keep_as_written_word_means_no_replacement(tmp_path):
    data = sb.default_settings()
    data["bk_overrides"] = {("екіпаж", "фугас"): None}
    sb.write_settings(_book(tmp_path), data)

    assert sb.read_settings(_book(tmp_path))[0]["bk_overrides"] == {("екіпаж", "фугас"): None}


# -------------------------
# Книга попередньої версії без параметра чи аркуша - дописується, значення лишаються
# -------------------------
def test_missing_parameter_and_sheet_are_added_keeping_values(tmp_path):
    data = sb.default_settings()
    data["unit"].update(UNIT)
    sb.write_settings(_book(tmp_path), data)
    workbook = load_workbook(_book(tmp_path))
    sheet = workbook[sb.SHEET_GENERAL]
    for row in sheet.iter_rows(min_row=4):
        if row[3].value == "unit.UAV_REPORT_LABEL":
            sheet.delete_rows(row[0].row)
            break
    del workbook[sb.SHEET_BK]
    workbook.save(_book(tmp_path))

    loaded, message = sb.load_settings(_book(tmp_path), str(tmp_path))

    assert "доповнено" in message
    assert loaded["unit"]["UNIT_COMPANY_UAV"] == "омега"
    assert "unit.UAV_REPORT_LABEL" in _general_values(_book(tmp_path))
    assert sb.SHEET_BK in load_workbook(_book(tmp_path)).sheetnames


def _general_values(path):
    sheet = load_workbook(path)[sb.SHEET_GENERAL]
    return {row[3].value: row[1].value for row in sheet.iter_rows(min_row=4) if row[3].value}


def _set_general_value(path, key, value):
    workbook = load_workbook(path)
    sheet = workbook[sb.SHEET_GENERAL]
    for row in sheet.iter_rows(min_row=4):
        if row[3].value == key:
            row[1].value = value
    workbook.save(path)
