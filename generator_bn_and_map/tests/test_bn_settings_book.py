"""Книга налаштувань resources/НАЛАШТУВАННЯ.xlsx - вигадані дані у tmp_path."""
import datetime
import json
import os

import pytest
from openpyxl import load_workbook

import index as bn_index
from bn_fixtures import make_data
from content.data_store import MANUAL_BN_KEYS, MANUAL_MAP_KEYS, save_data, split_data
from utils import settings_book
from utils.settings_book import (
    SHEET_GENERAL, SettingsError, default_settings, load_settings, read_settings, write_settings,
)


def _book(tmp_path, data=None):
    path = str(tmp_path / settings_book.SETTINGS_FILE_NAME)
    write_settings(path, default_settings() if data is None else data)
    return path


def _row(path, key):
    """→ номер рядка параметра key на аркуші «Загальні»."""
    workbook = load_workbook(path)
    try:
        sheet = workbook[SHEET_GENERAL]
        return next(row[0].row for row in sheet.iter_rows() if row[3].value == key)
    finally:
        workbook.close()


def _set_value(path, key, value):
    workbook = load_workbook(path)
    workbook[SHEET_GENERAL].cell(_row(path, key), 2).value = value
    workbook.save(path)


def test_book_keys_are_the_manual_keys_of_the_data_store():
    keys = {section: {p.key for p in settings_book.PARAMETERS if p.section == section}
            for section in ("unit", "bn", "map")}
    assert keys["bn"] == set(MANUAL_BN_KEYS) and keys["map"] == set(MANUAL_MAP_KEYS)
    assert keys["unit"] == set(make_data()["unit"])


def test_roundtrip_keeps_manual_part_of_data(tmp_path):
    manual = split_data(make_data())[0]
    data, outdated = read_settings(_book(tmp_path, manual))
    assert data == manual and not outdated
    assert read_settings(_book(tmp_path))[0] == default_settings()


def test_value_cells_are_text_so_excel_keeps_time(tmp_path):
    path = _book(tmp_path)
    workbook = load_workbook(path)
    cell = workbook[SHEET_GENERAL].cell(_row(path, "TIME"), 2)
    workbook.close()
    assert cell.number_format == "@" and cell.value == "06.00"


def test_empty_optional_value_is_left_out(tmp_path):
    path = _book(tmp_path)
    _set_value(path, "STAFF_COMMENT", None)
    _set_value(path, "TIME", "  ")
    data = read_settings(path)[0]
    assert "STAFF_COMMENT" not in data["map"] and "TIME" not in data["bn"]


def test_empty_required_value_names_row_and_label(tmp_path):
    path = _book(tmp_path)
    _set_value(path, "SHORT_UNIT_BATTALION", "")
    row = _row(path, "SHORT_UNIT_BATTALION")
    with pytest.raises(SettingsError, match=f"рядок {row} .«Батальйон коротко».: значення не заповнене"):
        read_settings(path)


def test_excel_numbers_and_times_become_text(tmp_path):
    path = _book(tmp_path)
    _set_value(path, "NUMBER", 7.0)
    _set_value(path, "TIME", datetime.time(5, 30))
    data = read_settings(path)[0]
    assert data["bn"]["NUMBER"] == "7" and data["bn"]["TIME"] == "05.30"
    _set_value(path, "TIME", "пів на шосту")
    with pytest.raises(SettingsError, match="ГГ.ХХ"):
        read_settings(path)


def test_new_book_from_legacy_data_json(tmp_path):
    legacy = tmp_path / "data.json"
    manual = split_data(make_data())[0]
    save_data(str(legacy), {**manual, "власний_ключ": 1, "unit": {**manual["unit"], "ЗАЙВЕ": "x"}})
    path = str(tmp_path / settings_book.SETTINGS_FILE_NAME)
    data, message = load_settings(path, str(legacy))
    assert data == manual
    assert "з data.json" in message and "власний_ключ" in message and "unit.ЗАЙВЕ" in message
    assert legacy.is_file()                                   # data.json лишається на місці
    assert load_settings(path, str(legacy)) == (manual, "")  # далі - лише книга


def test_legacy_without_required_value_asks_to_fill_it(tmp_path):
    legacy = tmp_path / "data.json"
    save_data(str(legacy), {"unit": {"SHORT_UNIT_BATTALION": "0 бат"}})
    with pytest.raises(SettingsError, match="Бригада"):
        load_settings(str(tmp_path / settings_book.SETTINGS_FILE_NAME), str(legacy))
    assert os.path.isfile(tmp_path / settings_book.SETTINGS_FILE_NAME)


def test_new_book_with_made_up_names_without_legacy(tmp_path):
    data, message = load_settings(str(tmp_path / settings_book.SETTINGS_FILE_NAME), str(tmp_path / "немає.json"))
    assert data == default_settings() and "вигаданими" in message


def test_outdated_book_is_completed_in_place(tmp_path):
    path = _book(tmp_path)
    _set_value(path, "PLATFORM_TYPE", "ІНШЕ")
    workbook = load_workbook(path)
    workbook[SHEET_GENERAL].delete_rows(_row(path, "KSP_NAME"))
    workbook.save(path)
    data, message = load_settings(path)
    assert "доповнено" in message and data["map"]["PLATFORM_TYPE"] == "ІНШЕ"
    assert _row(path, "KSP_NAME") and sorted(os.listdir(tmp_path)) == [settings_book.SETTINGS_FILE_NAME]


def test_missing_sheet_and_locked_book(tmp_path, monkeypatch):
    path = _book(tmp_path)
    workbook = load_workbook(path)
    workbook[SHEET_GENERAL].title = "Інше"
    workbook.save(path)
    with pytest.raises(SettingsError, match="немає аркуша «Загальні»"):
        read_settings(path)

    def locked(*args, **kwargs):
        raise PermissionError("зайнято")

    monkeypatch.setattr(settings_book.Workbook, "save", locked)
    with pytest.raises(SettingsError, match="закрийте книгу в Excel"):
        write_settings(path, default_settings())


def test_index_splits_oldest_data_json_and_creates_book(tmp_path, monkeypatch):
    data = make_data()
    data["pbd"] = {"points": []}
    legacy, auto = tmp_path / "data.json", tmp_path / "data_auto.json"
    save_data(str(legacy), data)
    book = str(tmp_path / settings_book.SETTINGS_FILE_NAME)
    monkeypatch.setattr(bn_index, "SETTINGS_FILE_NAME", book)
    monkeypatch.setattr(bn_index, "LEGACY_DATA_FILE_NAME", str(legacy))
    monkeypatch.setattr(bn_index, "DATA_AUTO_FILE_NAME", str(auto))
    messages = []
    monkeypatch.setattr(bn_index, "print_green", messages.append)
    monkeypatch.setattr(bn_index, "print_purple", messages.append)
    settings = bn_index._load_settings()
    assert settings == split_data(data)[0]
    assert json.loads(auto.read_text(encoding="utf-8"))["bn_document"] == data["bn"]["document"]
    assert len(messages) == 2 and "data_auto.json" in messages[0] and "НАЛАШТУВАННЯ.xlsx" in messages[1]
    # Книга вже є - data.json більше не читається.
    save_data(str(legacy), {"unit": {"SHORT_UNIT_BATTALION": "інше"}})
    assert bn_index._load_settings() == settings


def test_index_reports_settings_error(tmp_path, monkeypatch):
    book = _book(tmp_path)
    _set_value(book, "FULL_UNIT_BUT", None)
    monkeypatch.setattr(bn_index, "SETTINGS_FILE_NAME", book)
    errors = []
    monkeypatch.setattr(bn_index, "print_red", errors.append)
    assert bn_index._load_settings() is None
    assert "Батальйон повністю" in errors[0]
