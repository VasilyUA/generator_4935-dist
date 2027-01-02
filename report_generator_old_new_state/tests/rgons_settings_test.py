import json
import sys
from pathlib import Path

import pytest
from openpyxl import load_workbook

sys.path.append(str(Path(__file__).resolve().parent.parent))

from utils import settings_book as sb

# Вигадані назви - у тестах ніколи не пишемо реальних.
UNIT = {"FULL_MILITARY_UNIT": "військової частини А0000", "BATTALION_GENITIVE": "9 батальйону",
        "PERSONEL_LIST_SHEET_NAME": "Штат"}


def _paths(tmp_path):
    return str(tmp_path / sb.SETTINGS_FILE_NAME), str(tmp_path / sb.LEGACY_DATA_FILE_NAME)


def _set_value(path, key, value):
    workbook = load_workbook(path)
    for row in workbook[sb.SHEET_GENERAL].iter_rows(min_row=4):
        if row[3].value == key:
            row[1].value = value
    workbook.save(path)


def test_book_created_from_legacy_data_json(tmp_path):
    book, legacy = _paths(tmp_path)
    Path(legacy).write_text(json.dumps({"unit": UNIT}, ensure_ascii=False), encoding="utf-8")

    data, message = sb.load_settings(book, legacy)

    assert data == {"unit": UNIT}
    assert "data.json" in message


def test_value_missing_in_legacy_data_json_must_be_filled(tmp_path):
    # Попередня версія не мала батальйону в data.json - книга створюється, а
    # програма просить вписати його, замість підставляти вигадану назву.
    book, legacy = _paths(tmp_path)
    Path(legacy).write_text(json.dumps({"unit": {"FULL_MILITARY_UNIT": "військової частини А0000",
                                                 "PERSONEL_LIST_SHEET_NAME": "Штат"}}), encoding="utf-8")

    with pytest.raises(sb.SettingsError, match="Батальйон.*не заповнене"):
        sb.load_settings(book, legacy)
    assert Path(book).exists()


def test_book_created_with_fictional_defaults_without_legacy(tmp_path):
    book, legacy = _paths(tmp_path)

    data, message = sb.load_settings(book, legacy)

    assert data == sb.default_settings()
    assert "вигаданими" in message


def test_existing_book_read_without_message(tmp_path):
    book, legacy = _paths(tmp_path)
    sb.write_settings(book, {"unit": UNIT})

    assert sb.load_settings(book, legacy) == ({"unit": UNIT}, "")


def test_renaming_battalion_is_one_cell(tmp_path):
    book, legacy = _paths(tmp_path)
    sb.write_settings(book, {"unit": UNIT})
    _set_value(book, "BATTALION_GENITIVE", "нова назва батальйону")

    assert sb.load_settings(book, legacy)[0]["unit"]["BATTALION_GENITIVE"] == "нова назва батальйону"


def test_parameter_missing_in_old_book_is_added_and_must_be_filled(tmp_path):
    book, legacy = _paths(tmp_path)
    sb.write_settings(book, {"unit": UNIT})
    workbook = load_workbook(book)
    sheet = workbook[sb.SHEET_GENERAL]
    for row in sheet.iter_rows(min_row=4):
        if row[3].value == "BATTALION_GENITIVE":
            sheet.delete_rows(row[0].row)
            break
    workbook.save(book)

    with pytest.raises(sb.SettingsError, match="Батальйон.*не заповнене"):
        sb.load_settings(book, legacy)
    keys = [row[3].value for row in load_workbook(book)[sb.SHEET_GENERAL].iter_rows(min_row=4)]
    assert "BATTALION_GENITIVE" in keys
