import json
from datetime import datetime

import openpyxl
import pytest

from content.positions import unit_from_suffixes
from duties_fixtures import DATA_EXAMPLE, LANTERN_EXAMPLE
from generators.lantern import LANTERN_KEYS
from utils import settings_book
from utils.settings_book import (
    AUTO, FROM_ROSTER, NEWEST, OMIT, SECTIONS, SHEET_GENERAL, SHEET_POSITION_NAMES, SettingsError, add_position_names,
    default_settings, load_settings, read_settings, write_settings,
)

APPROVAL_SECTION = "Затвердження (титульний аркуш)"
LANTERN_SECTION = "Ліхтарик (останній аркуш)"


def _values(path):
    """{параметр: значення клітинки} аркуша «Загальні»."""
    sheet = openpyxl.load_workbook(path)[SHEET_GENERAL]
    return {row[3].value: row[1].value for row in sheet.iter_rows(min_row=4) if row[3].value}


def _set_value(path, key, value):
    workbook = openpyxl.load_workbook(path)
    sheet = workbook[SHEET_GENERAL]
    row = next(row for row in sheet.iter_rows(min_row=4) if row[3].value == key)
    row[1].value = value
    workbook.save(path)


def test_new_book_has_no_empty_values_and_reads_back_as_defaults(tmp_path):
    path = tmp_path / "НАЛАШТУВАННЯ.xlsx"
    data, message = load_settings(str(path))
    assert "Створено" in message and data == default_settings()
    values = _values(path)
    assert all(value not in (None, "") for value in values.values())
    assert values["roster.file"] == NEWEST and values["unit.SETTLEMENT"] == OMIT
    assert values["signer.name"] == FROM_ROSTER and values["blank_rows"] == AUTO and values["duplex"] == "Ні"
    assert load_settings(str(path)) == (default_settings(), "")


def test_book_is_created_from_legacy_data_json(tmp_path):
    legacy = tmp_path / "data.json"
    legacy.write_text(json.dumps(DATA_EXAMPLE, ensure_ascii=False), encoding="utf-8")
    path = tmp_path / "НАЛАШТУВАННЯ.xlsx"
    data, message = load_settings(str(path), str(legacy))
    assert "data.json" in message
    expected = json.loads(json.dumps(DATA_EXAMPLE))
    expected["roster"]["position_names"] = {}
    # У data.json їх ще не було.
    expected["approver"] = default_settings()["approver"]
    expected["lantern"] = default_settings()["lantern"]
    expected["statute_without_navy"] = True
    assert data == expected
    assert read_settings(str(path))[0] == expected


def test_values_are_parsed_by_kind(tmp_path):
    path = tmp_path / "НАЛАШТУВАННЯ.xlsx"
    write_settings(str(path), default_settings())
    _set_value(path, "roster.include_if_contains", "1 батальйону\nвзводу")
    _set_value(path, "duplex", "так")
    _set_value(path, "blank_rows", 15)
    _set_value(path, "unit.SETTLEMENT", "м. Київ")
    data, _, missing = read_settings(str(path))
    assert missing == []
    assert data["roster"]["include_if_contains"] == ["1 батальйону", "взводу"]
    assert data["duplex"] is True and data["blank_rows"] == 15 and data["unit"]["SETTLEMENT"] == "м. Київ"


@pytest.mark.parametrize("key, value, expected", [
    ("blank_rows", "багато", "ціле число"),
    ("duplex", "можливо", "«Так» або «Ні»"),
])
def test_wrong_value_names_sheet_row_and_parameter(tmp_path, key, value, expected):
    path = tmp_path / "НАЛАШТУВАННЯ.xlsx"
    write_settings(str(path), default_settings())
    _set_value(path, key, value)
    with pytest.raises(SettingsError, match=expected) as error:
        read_settings(str(path))
    assert f"аркуш «{SHEET_GENERAL}», рядок" in str(error.value)


def test_book_without_parameter_or_names_sheet_is_completed_in_place(tmp_path):
    path = tmp_path / "НАЛАШТУВАННЯ.xlsx"
    settings = default_settings()
    settings["blank_rows"] = 30
    write_settings(str(path), settings)
    workbook = openpyxl.load_workbook(path)
    sheet = workbook[SHEET_GENERAL]
    row = next(row for row in sheet.iter_rows(min_row=4) if row[3].value == "duplex")
    sheet.delete_rows(row[0].row)
    del workbook[SHEET_POSITION_NAMES]
    workbook.save(path)
    data, message = load_settings(str(path))
    assert message == "" and data["blank_rows"] == 30
    assert "duplex" in _values(path) and SHEET_POSITION_NAMES in openpyxl.load_workbook(path).sheetnames
    assert read_settings(str(path))[2] == []


def _write_earlier_version(path, data, monkeypatch, without=APPROVAL_SECTION):
    """Книга, як її записувала версія без розділу without і зі старим
    поясненням населеного пункту."""
    with monkeypatch.context() as patch:
        patch.setattr(settings_book, "SECTIONS", tuple(section for section in SECTIONS if section[0] != without))
        write_settings(str(path), data)
    workbook = openpyxl.load_workbook(path)
    sheet = workbook[SHEET_GENERAL]
    row = next(row for row in sheet.iter_rows(min_row=4) if row[3].value == "unit.SETTLEMENT")
    row[2].value = "Над роком на титульному аркуші. «не вказувати» - рядок лишається порожнім."
    sheet["F5"] = "примітка користувача"
    workbook.save(path)


def test_earlier_version_book_is_updated_in_place_silently(tmp_path, monkeypatch):
    path = tmp_path / "НАЛАШТУВАННЯ.xlsx"
    settings = default_settings()
    settings["unit"]["SETTLEMENT"] = "н.п. Н.П.1"
    settings["blank_rows"] = 30
    _write_earlier_version(path, settings, monkeypatch)
    assert read_settings(str(path))[2] == ["approver.position", "approver.rank", "approver.name", "approver.date"]

    data, message = load_settings(str(path))
    assert message == "" and data == {**settings, "roster": {**settings["roster"], "position_names": {}}}
    assert list(tmp_path.iterdir()) == [path]  # без копії «до оновлення»
    sheet = openpyxl.load_workbook(path)[SHEET_GENERAL]
    rows = [[cell.value for cell in row[:4]] for row in sheet.iter_rows(min_row=4)]
    band = rows.index([f"■ {APPROVAL_SECTION}", None, None, None])
    assert [row[3] for row in rows[band + 1:]] == [
        "approver.position", "approver.rank", "approver.name", "approver.date"]
    assert [row[1] for row in rows[band + 1:]] == [OMIT, OMIT, OMIT, AUTO]
    settlement = next(row for row in rows if row[3] == "unit.SETTLEMENT")
    assert settlement[1] == "н.п. Н.П.1" and "лише рік" in str(settlement[2])
    assert sheet["F5"].value == "примітка користувача"
    assert read_settings(str(path))[2] == []


def test_book_without_lantern_gets_it_and_keeps_user_values(tmp_path, monkeypatch):
    path = tmp_path / "НАЛАШТУВАННЯ.xlsx"
    settings = default_settings()
    settings["approver"] = {"position": "Командир військової частини А0000", "rank": "полковник",
                            "name": "Перший ПЕРШИЙ", "date": "__.01.2027"}
    settings["blank_rows"] = 200
    _write_earlier_version(path, settings, monkeypatch, without=LANTERN_SECTION)
    before = _values(path)

    data, message = load_settings(str(path))
    assert message == "" and data == settings
    after = _values(path)
    assert {key: value for key, value in after.items() if key in before} == before
    assert list(after)[-9:] == [f"lantern.{key}" for key in (*LANTERN_KEYS, "date")]
    assert after["lantern.copies"] == "Надруковано в двох примірниках"
    assert after["lantern.copy_2"] == OMIT and after["lantern.date"] == AUTO


def test_lantern_rows_are_read_in_order_of_lines(tmp_path):
    # Порядок рядків розділу в книзі - той самий, що й рядків на аркуші.
    parameters = next(parameters for name, parameters in SECTIONS if name == LANTERN_SECTION)
    assert [parameter.key for parameter in parameters] == [f"lantern.{key}" for key in (*LANTERN_KEYS, "date")]
    path = tmp_path / "НАЛАШТУВАННЯ.xlsx"
    write_settings(str(path), {**default_settings(), "lantern": LANTERN_EXAMPLE})
    assert read_settings(str(path))[0]["lantern"] == LANTERN_EXAMPLE
    _set_value(path, "lantern.workstation", OMIT)
    assert read_settings(str(path))[0]["lantern"]["workstation"] == ""


def test_date_typed_in_excel_is_read_as_written(tmp_path):
    # «02.12.2026», набране в Excel, стає датою, а не текстом.
    path = tmp_path / "НАЛАШТУВАННЯ.xlsx"
    write_settings(str(path), default_settings())
    _set_value(path, "lantern.date", datetime(2026, 12, 2))
    _set_value(path, "approver.date", datetime(2027, 1, 5))
    data = read_settings(str(path))[0]
    assert data["lantern"]["date"] == "02.12.2026" and data["approver"]["date"] == "05.01.2027"


def test_current_book_is_not_rewritten(tmp_path):
    path = tmp_path / "НАЛАШТУВАННЯ.xlsx"
    write_settings(str(path), default_settings())
    before = path.read_bytes()
    assert load_settings(str(path)) == (default_settings(), "")
    assert path.read_bytes() == before


def test_book_open_in_excel_is_read_without_update(tmp_path, monkeypatch):
    path = tmp_path / "НАЛАШТУВАННЯ.xlsx"
    _write_earlier_version(path, default_settings(), monkeypatch)

    def locked(_):
        raise PermissionError("файл відкрито в Excel")

    monkeypatch.setattr(settings_book, "_update_in_place", locked)
    assert load_settings(str(path)) == (default_settings(), "")


def test_approver_values_are_read(tmp_path):
    path = tmp_path / "НАЛАШТУВАННЯ.xlsx"
    write_settings(str(path), default_settings())
    _set_value(path, "approver.position", "Командир військової частини А0000")
    _set_value(path, "approver.rank", "полковник")
    _set_value(path, "approver.name", "Перший ПЕРШИЙ")
    assert read_settings(str(path))[0]["approver"] == {
        "position": "Командир військової частини А0000", "rank": "полковник", "name": "Перший ПЕРШИЙ", "date": ""}


def test_position_names_are_read_and_missing_rows_added_once(tmp_path):
    path = tmp_path / "НАЛАШТУВАННЯ.xlsx"
    write_settings(str(path), default_settings(), [("X001A", "Стрілець", "Стрілець 1 відділення роти")])
    assert add_position_names(str(path), [("X001A", "Стрілець"), ("X002A", "Водій")]) == 1
    assert add_position_names(str(path), [("X002A", "Водій")]) == 0
    data, names, _ = read_settings(str(path))
    assert names == [("X001A", "Стрілець", "Стрілець 1 відділення роти"), ("X002A", "Водій", "")]
    assert data["roster"]["position_names"] == {"X001A": "Стрілець 1 відділення роти"}


def test_unit_names_from_roster_chain():
    assert unit_from_suffixes(["1 батальйону X військової частини А0000", "1 батальйону X"]) == {
        "BATTALION_GENITIVE": "1 батальйону X",
        "MILITARY_UNIT_GENITIVE": "військової частини А0000",
        "MILITARY_UNIT": "Військова частина А0000",
    }
    assert unit_from_suffixes([]) == {}
