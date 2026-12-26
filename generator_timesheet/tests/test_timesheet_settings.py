"""Книга налаштувань resources/НАЛАШТУВАННЯ.xlsx (utils/project_settings.py,
utils/settings_book.py) - на синтетичних книгах у tmp_path, без справжніх
resources/."""
import dataclasses
import gc
import json
import zipfile
from datetime import datetime

import pytest
from openpyxl import Workbook, load_workbook
from openpyxl.cell.cell import MergedCell

from utils import default_statuses
from utils import project_settings as ps
from utils import settings_book as sb
from utils import status_rules as sr

_FIRST = "ПЕРШИЙ Перший Перший"
_SECOND = "ДРУГИЙ Другий Другий"


def _data(**overrides):
    data = {
        "unit": {
            "SHORT_UNIT_BATTALION": "0 бат",
            "SHORT_UNIT_BRIGADE": "00 обрбр",
            "FULL_UNIT_BUT": "0 батальйону",
            "FULL_MILITARY_UNIT": "військової частини А0000",
        },
        "groups": {"SPECIAL_TASK_GROUP": "РТГР «Назва»", "BCHS_SIGNAL_GROUP_NAME": "Група БЧС"},
        "INFORMATION_UNIT_KEEP_FILE_NAME": "Підрозділ 9.xlsx",
        "company_sections": {"SEQUENCE": ["альфа", "бета"]},
        "SUBDIVISION_MINIMUM_ON_30": {"альфа": 2},
        "EXCLUDE_NAMES": [_FIRST, _SECOND],
        "EXCLUDE_ABSENT_FROM_INFORMATION_UNIT": [_SECOND],
        "EXCLUDE_FROM_PAYMENTS_REVIEW": [{"date": "05.11.2026", "name": _FIRST}],
        "EXCLUDE_FROM_REVIEW": [{"date": "05.11.2026", "name": _FIRST}, {"date": "06.11.2026", "name": _SECOND}],
        "IGNORE_LISTS": {
            "BOOK_61": [{"period": "31.10.2026", "name": _FIRST}],
            "CVS": [],
            "COMBAT_TRAINING_JOURNAL": [],
            "TREATMENT_JOURNAL": [{"period": "31.10.2026-30.11.2026", "name": _SECOND}],
            "PPP": [],
            "UNIT_REPORTS": [{"period": "17.12.2026", "name": _SECOND}],
            "UNIT_SCHEDULES": [{"period": "01.12.2026-03.12.2026", "name": _FIRST}],
            "PAYMENT_RULES": [],
        },
    }
    data.update(overrides)
    return data


def _write(tmp_path, data=None):
    path = tmp_path / sb.SETTINGS_FILE_NAME
    ps.write_settings(str(path), data or _data())
    return path


def _locate(workbook, table, header):
    """(аркуш, {заголовок: колонка}, рядки даних) таблиці table книги - від
    смуги "■ table" на її аркуші до наступної смуги; рядок заголовків - перший
    рядок таблиці, де є заголовок header."""
    sheet, _label, first_row, last_row = sb.locate_table(workbook, ps.PLACE[table], table)
    last_row = last_row or sheet.max_row
    for row in range(first_row, last_row + 1):
        headers = {cell.value: cell.column for cell in sheet[row] if isinstance(cell.value, str)}
        if header in headers:
            return sheet, headers, range(row + 1, last_row + 1)
    raise AssertionError(f"у таблиці {table} немає заголовка {header}")


def _table_rows(workbook, table, header):
    """Заповнені рядки таблиці: значення колонок аркуша від A до останнього заголовка таблиці."""
    sheet, headers, rows = _locate(workbook, table, header)
    width = max(headers.values())
    values = [tuple(sheet.cell(row=row, column=column).value for column in range(1, width + 1)) for row in rows]
    return [row for row in values if any(value is not None for value in row)]


def _empty_row(sheet, headers, rows):
    """Перший порожній рядок таблиці (під даними - кілька порожніх рядків з рамками)."""
    return next(row for row in rows if all(sheet.cell(row=row, column=column).value is None for column in headers.values()))


def _set_cells(path, table, find_header, values, row_index=0):
    """Записує values ({заголовок: значення}) у рядок row_index даних таблиці
    table (None - у перший порожній рядок). Повертає номер рядка книги."""
    workbook = sb.load_editable(str(path))
    sheet, headers, rows = _locate(workbook, table, find_header)
    row = _empty_row(sheet, headers, rows) if row_index is None else rows[row_index]
    for header, value in values.items():
        sheet.cell(row=row, column=headers[header]).value = value
    sb.save_workbook(workbook, str(path))
    return row


def _write_former_layout(path, data=None, skip=(), hidden=()):
    """Книга колишнього вигляду: кожна таблиця - на власному аркуші з назвою
    таблиці, без смуг "■"; таблиць skip у книзі немає, аркуші hidden приховані."""
    workbook = sb.new_workbook()
    for table, section in ps._sections(data or _data()).items():
        if table in skip:
            continue
        if section.settings is not None:
            sheet = sb.write_settings_sheet(workbook, table, section.settings, section.values or {})
        else:
            sheet = sb.write_table(workbook, table, section.columns, section.rows, band_by=section.band_by)
        if table in hidden:
            sheet.sheet_state = "hidden"
    sb.save_workbook(workbook, str(path))
    return path


def test_settings_survive_a_round_trip_through_the_workbook(tmp_path):
    path = _write(tmp_path)

    assert ps.read_settings(str(path)) == ps.with_default_statuses(_data())


def test_optional_settings_round_trip_when_present(tmp_path):
    data = _data(BRIGADE_MILITARY_UNITS=["А0001", "А0002"])
    data["groups"]["REPORTS_SIGNAL_GROUP_NAME"] = "Група рапортів"

    assert ps.read_settings(str(_write(tmp_path, data))) == ps.with_default_statuses(data)


def test_review_pairs_of_both_files_share_one_row(tmp_path):
    rows = _table_rows(load_workbook(_write(tmp_path)), ps.REVIEW_SHEET, "ПІБ")

    assert rows == [
        (_FIRST, datetime(2026, 11, 5), "Так", "Так"),
        (_SECOND, datetime(2026, 11, 6), "Так", "Ні"),
    ]


def test_empty_review_flags_mean_both_files(tmp_path):
    path = _write(tmp_path)
    _set_cells(path, ps.REVIEW_SHEET, "ПІБ", {"ОБЛІК для виплат": None}, row_index=1)

    data = ps.read_settings(str(path))

    assert {"date": "06.11.2026", "name": _SECOND} in data["EXCLUDE_FROM_PAYMENTS_REVIEW"]


def test_columns_may_be_reordered_and_extra_columns_are_ignored(tmp_path):
    path = _write(tmp_path)
    workbook = sb.load_editable(str(path))
    sheet, _headers, rows = _locate(workbook, ps.IGNORE_SHEET, "ПІБ")
    header_row = rows[0] - 1
    for row in (header_row, *rows):
        for column in range(1, 6):
            sheet.cell(row=row, column=column).value = None
    table = [
        ["Примітка", "Кінець", "Книга", "ПІБ", "Початок"],
        ["моя примітка", None, "book61", _FIRST, "31.10.2026"],
        [None, None, None, None, None],
        ["рядок лише з приміткою - пропускається", None, None, None, None],
    ]
    for row, values in zip((header_row, *rows), table):
        for column, value in enumerate(values, start=1):
            sheet.cell(row=row, column=column).value = value
    workbook.save(path)

    assert ps.read_settings(str(path))["IGNORE_LISTS"]["BOOK_61"] == [{"period": "31.10.2026", "name": _FIRST}]

    sheet.cell(row=rows[3], column=3).value = "book61"
    workbook.save(path)
    with pytest.raises(sb.SettingsError, match=f'рядок {rows[3]}, колонка "ПІБ": клітинка не може бути порожньою'):
        ps.read_settings(str(path))


def test_book_may_be_named_by_its_technical_key(tmp_path):
    path = _write(tmp_path)
    _set_cells(path, ps.IGNORE_SHEET, "Звірка", {"Звірка": "treatment_journal"})

    lists = ps.read_settings(str(path))["IGNORE_LISTS"]

    assert lists["TREATMENT_JOURNAL"][0] == {"period": "31.10.2026", "name": _FIRST}


def test_unknown_book_names_the_allowed_ones(tmp_path):
    path = _write(tmp_path)
    _set_cells(path, ps.IGNORE_SHEET, "Звірка", {"Звірка": "книга 62"})

    with pytest.raises(sb.SettingsError, match="невідома звірка 'книга 62' - можна: book61, ЦВС"):
        ps.read_settings(str(path))


def test_bad_date_names_the_sheet_row_and_column(tmp_path):
    path = _write(tmp_path)
    row = _set_cells(path, ps.REVIEW_SHEET, "Дата", {"Дата": "06.092026"})

    with pytest.raises(sb.SettingsError) as error:
        ps.read_settings(str(path))

    assert str(error.value) == (
        f'НАЛАШТУВАННЯ.xlsx, аркуш "Люди", таблиця "Без ручної перевірки", рядок {row}, колонка "Дата": '
        "очікується дата дд.мм.рррр, а не '06.092026'."
    )


def test_missing_required_setting_is_named(tmp_path):
    path = _write(tmp_path)
    workbook = sb.load_editable(str(path))
    sheet, headers, rows = _locate(workbook, ps.GENERAL_SHEET, sb.KEY_HEADER)
    row = next(row for row in rows if sheet.cell(row=row, column=headers[sb.KEY_HEADER]).value == "SHORT_UNIT_BATTALION")
    for column in headers.values():
        sheet.cell(row=row, column=column).value = None
    workbook.save(path)

    with pytest.raises(sb.SettingsError, match=r'немає рядка з параметром "Батальйон \(скорочено\)" \(SHORT_UNIT_BATTALION\)'):
        ps.read_settings(str(path))


def test_minimum_on_30_must_be_a_whole_number(tmp_path):
    path = _write(tmp_path)
    workbook = sb.load_editable(str(path))
    sheet, headers, rows = _locate(workbook, ps.SUBDIVISIONS_SHEET, "Підрозділ")
    sheet.cell(row=rows[0], column=headers[ps.MINIMUM_ON_30_HEADER]).value = "два"
    workbook.save(path)

    with pytest.raises(sb.SettingsError, match=f'рядок {rows[0]}, колонка "Мінімум на 30".*очікується ціле число'):
        ps.read_settings(str(path))


def test_minimum_on_30_is_read_per_subdivision_and_may_be_empty(tmp_path):
    """Рішення користувача: свій мінімум для кожного підрозділу; порожньо -
    підрозділ не перевіряється."""
    assert ps.read_settings(str(_write(tmp_path)))["SUBDIVISION_MINIMUM_ON_30"] == {"альфа": 2}


def test_book_without_the_minimum_on_30_column_has_no_minimums(tmp_path):
    """Книга, записана до правила мінімуму на 30 (і таблиця "Підрозділи"
    книги generator_br_and_report_for_money), такої колонки не має."""
    path = _write(tmp_path)
    workbook = sb.load_editable(str(path))
    sheet, headers, rows = _locate(workbook, ps.SUBDIVISIONS_SHEET, "Підрозділ")
    for row in (rows[0] - 1, *rows):
        sheet.cell(row=row, column=headers[ps.MINIMUM_ON_30_HEADER]).value = None
    workbook.save(path)

    data = ps.read_settings(str(path))

    assert data["SUBDIVISION_MINIMUM_ON_30"] == {} and data["company_sections"]["SEQUENCE"] == ["альфа", "бета"]


def test_old_table_title_of_the_people_list_is_still_read(tmp_path):
    """Таблиця "■ Ліміт категорії 100" (книги, записані до правила мінімуму
    на 30) - тепер "■ Не входять у мінімум на 30": стара назва читається так
    само, колонки "Днів" і "Колір" не читаються, а книга через це не вважається
    книгою старого вигляду (її не переписує й не зупиняє - лише оновлює на
    місці, test_book_of_an_earlier_version_is_updated_in_place)."""
    path = _write(tmp_path)
    workbook = sb.load_editable(str(path))
    sheet, _headers, rows = _locate(workbook, ps.ON_30_EXCLUDED_SHEET, "ПІБ")
    band_row = rows[0] - 3
    assert sheet.cell(row=band_row, column=1).value == sb.section_band_text(ps.ON_30_EXCLUDED_SHEET)
    sheet.cell(row=band_row, column=1).value = sb.section_band_text(ps.LEGACY_ON_30_EXCLUDED_SHEET)
    sheet.cell(row=rows[0] - 1, column=2).value = "Днів"
    sheet.cell(row=rows[0], column=2).value = 30
    workbook.save(path)

    assert ps.read_settings(str(path))["EXCLUDE_NAMES"] == [_FIRST, _SECOND]
    assert ps.missing_book_tables(str(path)) == []
    assert sb.unknown_bands(str(path), ps.BOOK_TABLES + ps.LEGACY_TABLES) == []


_PPD_SZCH = {"ППД", "СЗЧ"}


_MISSING_IN_ACTION = "безвіст"
_DTL = "ДТЛ"
_NOT_PAID = default_statuses.PAYMENT_NOT_PAID_STATUS
_LONG_TREATMENT = "PAYMENT_LONG_TREATMENT_STATUSES"
_DTL_OVERRIDES = [{"status": _DTL, "unit_status": "БПШП", "value": "100_ДТЛ"},
                  {"status": _DTL, "unit_status": "ВПБП", "value": "100_ВПБП"}]


def _write_earlier_version(path, monkeypatch):
    """Книга теперішнього вигляду, але така, як її писала давніша версія
    програми (реальна книга користувача): у таблиці "Загальні" - параметр
    "Ліміт днів категорії 100", у "Підрозділи" немає колонки "Мінімум на 30",
    на аркуші "Люди" - таблиця "■ Ліміт категорії 100" з колонками "Днів" і
    "Колір", у таблицях статусів - категорія 100_БЗ, у "Групи статусів" -
    група жовтого виділення ПІБ, якої вже немає (ps.OBSOLETE_GROUPS; посеред
    таблиці, де "Пояснення" - об'єднані клітинки), а в "Звірка з addons" полон
    - лише рядок book61 (без рядка ЦВС "В полоні", що з'явився пізніше -
    ps.ADDON_ROWS_ADDED_LATER). Груп "ОБЛІК ППП: має бути запис", "Лікування:
    понад 4 місяці потрібна ВЛК" і "Виплата 10 тис.: лише на посаді"
    (sr.GROUPS_ADDED_LATER) ще немає, як і книги ОБЛІК ППП, аркушів звірки
    підрозділів і "Виплати - посада і ВЛК" у списку й примітці колонки "Книга" таблиці "Ігнорування
    addons" (тепер "Звірка" таблиці "Ігнорування розбіжностей"), у
    "Конфлікт у рапортах" - рядка "СЗЧ | ППД | СЗЧ" (ps.CONFLICT_ROWS_ADDED_LATER),
    у "Заголовки рапорту" - рядка "безвіст | БЗ" (ps.HEADING_ROWS_ADDED_LATER), у
    "Статуси" ДТЛ ще без "Записати завжди" (ps.STATUS_PAYMENTS_ADDED_LATER) і
    без рядка НеВип (ps.STATUS_ROWS_ADDED_LATER), а в "Заміни для виплат" -
    рядків ДТЛ (ps.OVERRIDE_ROWS_ADDED_LATER)."""
    obsolete = sb.Setting("CONST_PAYMENT_CATEGORY_100_MAX_DAYS", sb.INT, label="Ліміт днів категорії 100",
                          note="Скільки днів поспіль у місяці можна мати категорію 100.")
    general_values = ps._general_values
    former_books = [label for key, label in ps.ADDON_BOOKS if key != "PPP"]
    former_book_column = dataclasses.replace(
        next(column for column in ps.IGNORE_COLUMNS if column.key == "book"), header="Книга", aliases=(),
        choices=tuple(former_books),
        note="Книга resources/addons (впізнається за вмістом, назва файлу не важить): " + ", ".join(former_books) + ".",
    )
    with monkeypatch.context() as patch:
        patch.setattr(ps, "GENERAL_SETTINGS", ps.GENERAL_SETTINGS[:-1] + (obsolete, ps.GENERAL_SETTINGS[-1]))
        patch.setattr(ps, "_general_values", lambda data: {**general_values(data), obsolete.key: 27})
        patch.setattr(ps, "SUBDIVISION_COLUMNS", ps.SUBDIVISION_COLUMNS[:1])
        patch.setattr(ps, "ON_30_EXCLUDED_COLUMNS", ps.LEGACY_ON_30_EXCLUDED_COLUMNS)
        patch.setattr(ps, "IGNORE_COLUMNS", tuple(former_book_column if column.key == "book" else column
                                                  for column in ps.IGNORE_COLUMNS))
        (obsolete_group_key, obsolete_group_label), = ps.OBSOLETE_GROUPS.items()
        obsolete_group = sb.Setting(obsolete_group_key, sb.LIST, required=False, label=obsolete_group_label,
                                    note="Дні з цими статусами виділення не дають.")
        former_groups = [setting for setting in sr.GROUP_SETTINGS if setting.key not in sr.GROUPS_ADDED_LATER]
        middle = next(index for index, setting in enumerate(former_groups)
                      if setting.key == "PAYMENT_ABSENT_FROM_FILES_EXEMPT_STATUSES") + 1
        patch.setattr(sr, "GROUP_SETTINGS", (*former_groups[:middle], obsolete_group, *former_groups[middle:]))
        data = _legacy_combined_category_data()
        data["STATUSES"] = [{**row, "payment": None} if row["code"] == _DTL else row for row in data["STATUSES"]
                            if row["code"] != _NOT_PAID]
        data["PAYMENT_STATUS_OVERRIDES"] = [row for row in data["PAYMENT_STATUS_OVERRIDES"] if row["status"] != _DTL]
        data["STATUS_GROUPS"] = {**{key: value for key, value in data["STATUS_GROUPS"].items()
                                    if key not in sr.GROUPS_ADDED_LATER},
                                 obsolete_group_key: ["БЗ", "полон"]}
        data["ADDON_STATUSES"] = [row for row in default_statuses.default_rule_data()["ADDON_STATUSES"]
                                  if not (row["status"] == "полон" and row["required"])]
        data["REPORT_CONFLICTS"] = [row for row in default_statuses.default_rule_data()["REPORT_CONFLICTS"]
                                    if {row["first"], row["second"]} != _PPD_SZCH]
        data["HEADING_RULES"] = [row for row in default_statuses.default_rule_data()["HEADING_RULES"]
                                 if row["keyword"] != _MISSING_IN_ACTION]
        ps.write_settings(str(path), data)
    workbook = sb.load_editable(str(path))
    sheet, headers, rows = _locate(workbook, ps.ON_30_EXCLUDED_SHEET, "ПІБ")
    sheet.cell(row=rows[0] - 3, column=1).value = sb.section_band_text(ps.LEGACY_ON_30_EXCLUDED_SHEET)
    sheet.cell(row=rows[0], column=headers["Днів"]).value = 30
    sheet.cell(row=rows[0], column=headers["Колір"]).value = sb.NO
    sheet, headers, rows = _locate(workbook, ps.IGNORE_SHEET, "Книга")
    sheet.cell(row=rows[0] - 3, column=1).value = sb.section_band_text(ps.LEGACY_IGNORE_SHEET)
    sb.save_workbook(workbook, str(path))
    return path


def _all_values(workbook, *sheet_names):
    return [cell.value for name in sheet_names for row in workbook[name].iter_rows() for cell in row
            if cell.value is not None]


def test_book_of_an_earlier_version_is_updated_in_place(tmp_path, monkeypatch, capsys):
    """Реальний випадок: після нової версії програми в книзі лишались рядок
    "Ліміт днів категорії 100" і таблиця "Ліміт категорії 100" з колонками
    "Днів" і "Колір", а колонки "Мінімум на 30", куди вписувати мінімум, не
    було - програма лише читала книгу так, наче застарілого немає. Тепер при
    запуску книга оновлюється на місці: застаріле зникає (і 100_БЗ теж), нова
    колонка з'являється, дані ті самі, копії "(до оновлення)" немає."""
    path = _write_earlier_version(tmp_path / sb.SETTINGS_FILE_NAME, monkeypatch)
    expected = ps.read_settings(str(path))
    assert expected["SUBDIVISION_MINIMUM_ON_30"] == {}
    # Групу, якої вже немає, програма не читає.
    assert set(expected["STATUS_GROUPS"]) == {setting.key for setting in sr.GROUP_SETTINGS}
    # Рядка полону для ЦВС у книзі ще немає - читається стандартний (у кінці),
    # рядок book61 - як був.
    captivity = [(row["book"], row["sheet"], row["required"]) for row in expected["ADDON_STATUSES"] if row["status"] == "полон"]
    assert captivity == [("book61", "Алф2", False), ("cvs", "В полоні", True)]
    assert expected["ADDON_STATUSES"][-1]["status"] == "полон"

    data = ps.load_settings(str(path))

    assert data == ps._with_equivalent_notes(ps.with_default_statuses(expected))
    assert ps.read_settings(str(path)) == expected
    assert [item.name for item in tmp_path.iterdir()] == [sb.SETTINGS_FILE_NAME]
    # Рішення користувача: оновлення книги - мовчки.
    assert capsys.readouterr().out == ""
    workbook = sb.load_editable(str(path))
    captivity = [row[1:4] for row in _table_rows(workbook, sr.ADDONS_SHEET, "Аркуш книги") if row[0] == "полон"]
    assert captivity == [("book61", "Алф2", sb.NO), ("ЦВС", "В полоні", sb.YES)]
    general = sb.read_key_values(workbook, ps.GENERAL_BOOK_SHEET, section=ps.GENERAL_SHEET)
    assert "CONST_PAYMENT_CATEGORY_100_MAX_DAYS" not in general and "BRIGADE_MILITARY_UNITS" in general
    assert "Ліміт днів категорії 100" not in _all_values(workbook, ps.GENERAL_BOOK_SHEET)
    sheet, headers, rows = _locate(workbook, ps.SUBDIVISIONS_SHEET, "Підрозділ")
    note = next(column.note for column in ps.SUBDIVISION_COLUMNS if column.header == ps.MINIMUM_ON_30_HEADER)
    assert sheet.cell(row=rows[0] - 1, column=headers[ps.MINIMUM_ON_30_HEADER]).comment.text == note
    people, headers, rows = _locate(workbook, ps.ON_30_EXCLUDED_SHEET, "ПІБ")
    assert set(headers) == {"ПІБ"}
    assert all(people.cell(row=row, column=column).value is None for row in rows for column in (2, 3))
    rules = [cells for validation in people.data_validations.dataValidation for cells in validation.sqref.ranges]
    rules += [cells for formatting in people.conditional_formatting for cells in formatting.sqref.ranges]
    assert rules and not any(cells.min_row in rows for cells in rules)
    assert not any("100_БЗ" in str(value) for value in _all_values(workbook, ps.STATUSES_BOOK_SHEET, ps.PAYMENTS_BOOK_SHEET))
    assert _table_rows(workbook, ps.PRIORITY_SHEET, "Перемагає") == [
        ("БЗ", "Розп", "БЗ"), ("полон", "Розп", "полон"), ("Інт", "Розп", "Інт"), ("НОВ", "БЗВП", "НОВ"),
    ]
    instructions = " ".join(str(value) for value in _all_values(workbook, sb.INSTRUCTIONS_SHEET))
    assert ps.ON_30_EXCLUDED_SHEET in instructions and ps.LEGACY_ON_30_EXCLUDED_SHEET not in instructions
    groups = sb.read_key_values(workbook, ps.STATUSES_BOOK_SHEET, section=sr.GROUPS_SHEET)
    assert list(groups) == [setting.key for setting in sr.GROUP_SETTINGS]
    assert "Виділення ПІБ: не враховувати" not in _all_values(workbook, ps.STATUSES_BOOK_SHEET)
    # "Пояснення" кожної групи, як і раніше, - на чотири об'єднані клітинки.
    group_rows = [row for row, _value in groups.values()]
    merged = {(cells.min_row, cells.min_col, cells.max_col) for cells in workbook[ps.STATUSES_BOOK_SHEET].merged_cells.ranges}
    assert all((row, 3, 6) in merged for row in group_rows)
    # Групу, що з'явилась пізніше, дописано в кінці таблиці - зі стандартними
    # статусами. "Ігнорування addons" тепер "Ігнорування розбіжностей", колонка
    # "Книга" - "Звірка"; ОБЛІК ППП і аркуші звірки підрозділів - у її списку
    # і в примітці до неї.
    assert groups["ADDON_PPP_STATUSES"][1] == ", ".join(default_statuses.ADDON_PPP_STATUSES)
    # Групи перевірки ОБЛІК для виплат (рішення користувача 22.12.2026) - теж.
    assert groups["PAYMENT_LONG_TREATMENT_STATUSES"][1] == ", ".join(default_statuses.PAYMENT_LONG_TREATMENT_STATUSES)
    assert groups["PAYMENT_POSITION_REQUIRED_VALUES"][1] == "10, 10_МЕД"
    assert expected["STATUS_GROUPS"]["PAYMENT_POSITION_REQUIRED_VALUES"] == [10, "10_МЕД"]
    ignore, headers, rows = _locate(workbook, ps.IGNORE_SHEET, "Звірка")
    assert ignore.cell(row=rows[0] - 3, column=1).value == sb.section_band_text(ps.IGNORE_SHEET)
    assert ignore.cell(row=rows[0] - 2, column=1).value == ps.TABLE_HINTS[ps.IGNORE_SHEET]
    book = headers["Звірка"]
    lists = [validation.formula1 for validation in ignore.data_validations.dataValidation
             if any(cells.min_col == book and cells.min_row in rows for cells in validation.sqref.ranges)]
    new_labels = (sr.PPP_BOOK_LABEL, *(label for _key, label in ps.UNIT_CHECKS))
    assert lists and all(label in formula for formula in lists for label in new_labels)
    assert all(label in ignore.cell(row=rows[0] - 1, column=book).comment.text for label in new_labels)
    assert ps.LEGACY_IGNORE_SHEET not in instructions
    # Пара ППД/СЗЧ, що з'явилась пізніше, - останнім рядком "Конфлікт у рапортах".
    assert expected["REPORT_CONFLICTS"][-1] == {"first": "СЗЧ", "second": "ППД", "winner": "СЗЧ"}
    assert _table_rows(workbook, sr.REPORT_CONFLICTS_SHEET, "Перемагає")[-1][:3] == ("СЗЧ", "ППД", "СЗЧ")
    # Заголовок "Безвісти зниклі:" (рапорт 20.12.2026) - останнім рядком "Заголовки рапорту".
    assert expected["HEADING_RULES"][-1] == {"keyword": _MISSING_IN_ACTION, "status": "БЗ"}
    heading_row = _table_rows(workbook, sr.HEADINGS_SHEET, "Статус")[-1]  # "Слова в заголовку" - дві колонки аркуша
    assert (heading_row[0], heading_row[-1]) == (_MISSING_IN_ACTION, "БЗ")
    # ДТЛ - 10_МЕД, а після бойового поранення - 100 тис. (рішення користувача 22.12.2026).
    assert next(row for row in expected["STATUSES"] if row["code"] == _DTL)["payment"] == "10_МЕД"
    assert expected["PAYMENT_STATUS_OVERRIDES"][-2:] == _DTL_OVERRIDES
    assert _statuses(path)[_DTL]["payment"] == "10_МЕД"
    assert _table_rows(workbook, ps.OVERRIDES_SHEET, "Записати")[-2:] == [
        (_DTL, "БПШП", "100_ДТЛ"), (_DTL, "ВПБП", "100_ВПБП")]
    # НеВип - не виплачувати (рішення користувача 23.12.2026): останнім рядком
    # "Статуси", зі своїм кольором і поясненням.
    not_paid = next(row for row in default_statuses.default_status_data()["STATUSES"] if row["code"] == _NOT_PAID)
    assert expected["STATUSES"][-1] == not_paid and not_paid["color"] == default_statuses.STATUS_COLORS[_NOT_PAID]
    assert _statuses(path)[_NOT_PAID] == not_paid

    # Користувач вписує мінімум у нову колонку - програма його читає; книга вже
    # нова - більше не змінюється.
    _set_cells(path, ps.SUBDIVISIONS_SHEET, "Підрозділ", {ps.MINIMUM_ON_30_HEADER: 3})
    before = path.read_bytes()
    assert ps.load_settings(str(path))["SUBDIVISION_MINIMUM_ON_30"] == {"альфа": 3}
    assert path.read_bytes() == before and capsys.readouterr().out == ""


def test_own_row_for_a_pair_added_later_is_kept(tmp_path):
    """Пару ППД/СЗЧ уже вписано у "Конфлікт у рапортах" з іншим переможцем -
    вибір користувача лишається, другого рядка для пари не з'являється."""
    data = _data(REPORT_CONFLICTS=[
        *(row for row in default_statuses.default_rule_data()["REPORT_CONFLICTS"] if {row["first"], row["second"]} != _PPD_SZCH),
        {"first": "ППД", "second": "СЗЧ", "winner": "ППД"},
    ])
    path = _write(tmp_path, data)
    before = path.read_bytes()

    loaded = ps.load_settings(str(path))

    assert [row for row in loaded["REPORT_CONFLICTS"] if {row["first"], row["second"]} == _PPD_SZCH] == [
        {"first": "ППД", "second": "СЗЧ", "winner": "ППД"},
    ]
    assert _rules(path)["STATUS_CONFLICT_OVERRIDES"][frozenset(_PPD_SZCH)] == "ППД"
    assert path.read_bytes() == before


def test_own_dtl_payment_and_override_are_kept(tmp_path):
    """Свій запис ДТЛ у "Записати завжди" і своя заміна ДТЛ | БПШП - вибір
    користувача лишається, другого рядка для пари не з'являється; бракує
    лише рядка ДТЛ | ВПБП - його й дописано."""
    defaults = default_statuses.default_status_data()
    statuses = [{**row, "payment": "10"} if row["code"] == _DTL else row for row in defaults["STATUSES"]]
    overrides = [*(row for row in defaults["PAYMENT_STATUS_OVERRIDES"] if row["status"] != _DTL),
                 {"status": _DTL, "unit_status": "БПШП", "value": "100_БПШП"}]
    path = _write(tmp_path, _data(STATUSES=statuses, PAYMENT_STATUS_OVERRIDES=overrides))

    loaded = ps.load_settings(str(path))

    assert next(row for row in loaded["STATUSES"] if row["code"] == _DTL)["payment"] == 10
    assert [row for row in loaded["PAYMENT_STATUS_OVERRIDES"] if row["status"] == _DTL] == [
        {"status": _DTL, "unit_status": "БПШП", "value": "100_БПШП"}, _DTL_OVERRIDES[1]]
    assert ps.read_settings(str(path))["PAYMENT_STATUS_OVERRIDES"][-2:] == [
        {"status": _DTL, "unit_status": "БПШП", "value": "100_БПШП"}, _DTL_OVERRIDES[1]]


def test_own_heading_row_for_missing_in_action_is_kept(tmp_path):
    """У "Заголовки рапорту" вже є свій рядок зі словами "безвісти" - другого
    рядка "безвіст" не з'являється, книга не змінюється."""
    data = _data(HEADING_RULES=[
        *(row for row in default_statuses.default_rule_data()["HEADING_RULES"] if row["keyword"] != _MISSING_IN_ACTION),
        {"keyword": "безвісти зниклі", "status": "БЗ"},
    ])
    path = _write(tmp_path, data)
    before = path.read_bytes()

    loaded = ps.load_settings(str(path))

    assert [row["keyword"] for row in loaded["HEADING_RULES"] if "безвіст" in row["keyword"]] == ["безвісти зниклі"]
    assert path.read_bytes() == before


def _set_treatment_texts(path, meaning, note, height=None):
    """"Що означає" статусу НеВип і пояснення групи лікування понад 4 місяці в
    книзі (height - висота рядка групи). Повертає рядок групи."""
    codes = [row["code"] for row in default_statuses.default_status_data()["STATUSES"]]
    _set_cells(path, ps.STATUSES_SHEET, "Статус", {"Що означає": meaning}, row_index=codes.index(_NOT_PAID))
    row = _set_group(path, _LONG_TREATMENT, "ШП, ВЛК")
    workbook = sb.load_editable(str(path))
    sheet, headers, _rows = _locate(workbook, sr.GROUPS_SHEET, sb.KEY_HEADER)
    sheet.cell(row=row, column=headers[sb.NOTE_HEADER]).value = note
    if height:
        sheet.row_dimensions[row].height = height
    sb.save_workbook(workbook, str(path))
    return row


def test_texts_of_a_changed_rule_become_current(tmp_path, capsys):
    """Правило лікування понад 4 місяці змінилось (рішення користувача
    25.12.2026: строк за ВЛК), а в книзі - пояснення, які програма писала
    раніше: стають теперішніми, мовчки, з висотою рядка під новий текст.
    Перелік статусів групи - користувача - лишається."""
    path = _write(tmp_path)
    sheet_name = ps.PLACE[sr.GROUPS_SHEET]
    (old_meaning,), (old_note,) = ps.OUTDATED_MEANINGS[_NOT_PAID], ps.OUTDATED_GROUP_NOTES[_LONG_TREATMENT]
    row = _set_treatment_texts(path, old_meaning, old_note, height=15)

    loaded = ps.load_settings(str(path))

    not_paid = next(row for row in default_statuses.default_status_data()["STATUSES"] if row["code"] == _NOT_PAID)
    assert next(row for row in loaded["STATUSES"] if row["code"] == _NOT_PAID) == not_paid
    assert loaded["STATUS_GROUPS"][_LONG_TREATMENT] == ["ШП", "ВЛК"]
    sheet = load_workbook(path)[sheet_name]
    values = [cell.value for cell in sheet[row]]
    note = next(setting.note for setting in sr.GROUP_SETTINGS if setting.key == _LONG_TREATMENT)
    assert note in values and "ШП, ВЛК" in values and sheet.row_dimensions[row].height > 15
    assert not_paid["meaning"] in _all_values(load_workbook(path), ps.PLACE[ps.STATUSES_SHEET])
    assert capsys.readouterr().out == ""

    before = path.read_bytes()
    ps.load_settings(str(path))
    assert path.read_bytes() == before


def test_own_texts_of_a_changed_rule_are_kept(tmp_path):
    path = _write(tmp_path)
    _set_treatment_texts(path, "Своє пояснення статусу", "Своя примітка до групи")
    before = path.read_bytes()

    loaded = ps.load_settings(str(path))

    assert next(row for row in loaded["STATUSES"] if row["code"] == _NOT_PAID)["meaning"] == "Своє пояснення статусу"
    assert path.read_bytes() == before


def test_book_open_in_excel_is_updated_at_the_next_run(tmp_path, monkeypatch, capsys):
    path = _write_earlier_version(tmp_path / sb.SETTINGS_FILE_NAME, monkeypatch)
    before = path.read_bytes()

    def locked(*_args):
        raise PermissionError("файл відкритий в Excel")

    with monkeypatch.context() as patch:
        patch.setattr(sb.os, "replace", locked)
        assert ps.load_settings(str(path))["EXCLUDE_NAMES"] == [_FIRST, _SECOND]
    assert path.read_bytes() == before
    assert [item.name for item in tmp_path.iterdir()] == [sb.SETTINGS_FILE_NAME]

    ps.load_settings(str(path))
    assert path.read_bytes() != before
    # Рішення користувача: оновлення книги - мовчки, і коли вдалось, і коли ні.
    assert capsys.readouterr().out == ""


def test_update_that_would_change_the_settings_is_not_saved(tmp_path, monkeypatch, capsys):
    """Оновлення на місці не змінює налаштувань: книга, прочитана назад, мусить
    дати те саме, інакше вона лишається як була."""
    path = _write(tmp_path)
    before = path.read_bytes()

    def rename_first_subdivision(workbook):
        area = sb.find_area(workbook, ps.GENERAL_BOOK_SHEET, ps.SUBDIVISIONS_SHEET, ps.SUBDIVISION_COLUMNS)
        sb.set_cells(area, area.first_row, {"name": "гамма"})
        return "зміна, якої не повинно бути"

    monkeypatch.setattr(ps, "_BOOK_UPDATES", (rename_first_subdivision,))

    assert ps.load_settings(str(path))["company_sections"]["SEQUENCE"] == ["альфа", "бета"]
    assert ps._update_in_place(str(path), ps.read_settings(str(path))) == []
    assert path.read_bytes() == before
    assert capsys.readouterr().out == ""
    assert [item.name for item in tmp_path.iterdir()] == [sb.SETTINGS_FILE_NAME]


def test_rows_are_rebuilt_only_when_they_fit_the_table(tmp_path):
    path = _write(tmp_path)
    workbook = sb.load_editable(str(path))
    area = sb.find_area(workbook, ps.PEOPLE_BOOK_SHEET, ps.ABSENT_SHEET, ps.ABSENT_COLUMNS)
    rows = list(area.rows())
    assert area.text(rows[0], "name") == _SECOND and area.text(rows[-1], "name") == ""

    assert not sb.rebuild_rows(area, [(rows[0], {})] * (len(rows) + 1))
    assert sb.rebuild_rows(area, [(rows[0], {}), (rows[0], {"name": _FIRST}), *[(row, {}) for row in rows[1:]]])

    assert [area.text(row, "name") for row in rows[:3]] == [_SECOND, _FIRST, ""]


def test_row_is_appended_only_where_a_blank_row_stays_before_the_next_table(tmp_path):
    """Під таблицею "Загальні" одразу порожній рядок і смуга "Підрозділи" -
    дописати рядок не можна; під останньою таблицею аркуша - можна, з тим самим
    оформленням (об'єднані клітинки "Пояснення" теж)."""
    path = _write(tmp_path)
    workbook = sb.load_editable(str(path))
    general = sb.find_area(workbook, ps.GENERAL_BOOK_SHEET, ps.GENERAL_SHEET, sb.SETTING_COLUMNS)
    groups = sb.find_area(workbook, ps.STATUSES_BOOK_SHEET, sr.GROUPS_SHEET, sb.SETTING_COLUMNS)
    last = groups.last_row

    assert not sb.append_row(general, {"key": "НОВИЙ", "value": "1"})
    assert sb.append_row(groups, {"label": "Нова група", "value": "ВП", "note": "Пояснення.", "key": "НОВА_ГРУПА"})

    sheet = groups.sheet
    assert groups.last_row == last + 1
    assert [groups.text(last + 1, key) for key in ("label", "value", "note", "key")] == ["Нова група", "ВП", "Пояснення.", "НОВА_ГРУПА"]
    spans = {(cells.min_col, cells.max_col) for cells in sheet.merged_cells.ranges if cells.min_row == last}
    assert spans and spans == {(cells.min_col, cells.max_col) for cells in sheet.merged_cells.ranges if cells.min_row == last + 1}
    assert sheet.cell(row=last + 1, column=groups.positions["value"]).fill.start_color.rgb == \
        sheet.cell(row=last, column=groups.positions["value"]).fill.start_color.rgb


def test_notes_keep_their_size_when_the_book_is_saved_again(tmp_path):
    """openpyxl не читає розміру приміток і записав би їх маленькими (пояснення
    колонки видно б лише частково) - книга, змінена на місці, зберігає їх
    такими, як їх пише програма."""
    path = _write(tmp_path)
    sb.save_workbook(sb.load_editable(str(path)), str(path))

    with zipfile.ZipFile(path) as archive:
        drawings = [archive.read(name).decode("utf-8") for name in archive.namelist() if name.endswith(".vml")]
    assert drawings and all("width:360px;height:160px" in drawing and "width:144px" not in drawing for drawing in drawings)


def test_list_sheets_may_be_missing_but_general_may_not(tmp_path):
    path = _write(tmp_path)
    workbook = sb.load_editable(str(path))
    sheet, _headers, rows = _locate(workbook, ps.ABSENT_SHEET, "ПІБ")  # остання таблиця аркуша "Люди"
    band_row = next(row for row in range(1, rows[0]) if sheet.cell(row=row, column=1).value == sb.section_band_text(ps.ABSENT_SHEET))
    for row in sheet.iter_rows(min_row=band_row, max_row=sheet.max_row):
        for cell in row:
            if not isinstance(cell, MergedCell):
                cell.value = None
    workbook.save(path)

    assert ps.read_settings(str(path))["EXCLUDE_ABSENT_FROM_INFORMATION_UNIT"] == []

    del workbook[ps.GENERAL_BOOK_SHEET]
    workbook.save(path)
    with pytest.raises(sb.SettingsError, match='немає таблиці "Загальні"'):
        ps.read_settings(str(path))


def _legacy_combined_category_data():
    """Налаштування так, як їх писала давніша версія: для виплат "БЗ", "полон"
    та "Інт" - спільне "100_БЗ" (у таблицях "Статуси", "Заміни для виплат",
    "Пріоритет статусів" і "Групи статусів")."""
    from utils import default_statuses

    statuses = default_statuses.default_status_data()
    rows = [{**row, "payment": "100_БЗ"} if row["code"] in ("БЗ", "полон", "Інт") else row for row in statuses["STATUSES"]]
    rows.append({"status": "100_БЗ", "code": "100_БЗ", "meaning": "Категорія 100 - зниклі безвісти, полонені, інтерновані",
                 "color": "FF00B0F0", "payment": None, "fallback": None})
    groups = dict(statuses["STATUS_GROUPS"])
    groups["PAYMENT_MISMATCH_COMPARABLE_STATUSES"] = [
        status for status in groups["PAYMENT_MISMATCH_COMPARABLE_STATUSES"] if status not in ("БЗ", "полон", "Інт")
    ] + ["100_БЗ"]
    groups["PAYMENT_ABSENT_FROM_FILES_EXEMPT_STATUSES"] = ["БЗ", "100_БЗ", "полон", "Інт", "СЗЧ"]
    return _data(
        STATUSES=rows,
        PAYMENT_STATUS_OVERRIDES=[*statuses["PAYMENT_STATUS_OVERRIDES"], {"status": "БЗ", "unit_status": "БЗ", "value": "100_БЗ"}],
        PAYMENT_STATUS_PRIORITY=[{"first": "БЗ", "second": "Розп", "winner": "БЗ"},
                                 {"first": "100_БЗ", "second": "Розп", "winner": "100_БЗ"},
                                 {"first": "НОВ", "second": "БЗВП", "winner": "НОВ"}],
        STATUS_GROUPS=groups,
    )


def test_old_book_with_the_combined_category_100_bz_is_read_without_it(tmp_path):
    """Рішення користувача: "100_БЗ" більше немає - в ОБЛІК для виплат "БЗ",
    "полон" та "Інт" лишаються собою (в одну категорію виплати їх об'єднує
    generator_br_and_report_for_money). У книзі, записаній раніше, ця
    категорія ще є (реальна книга - у шести місцях) - читається так, наче її
    немає: її статус і заміни на неї зникають, а в пріоритеті й групах вона -
    ці три статуси."""
    path = tmp_path / sb.SETTINGS_FILE_NAME
    ps.write_settings(str(path), _legacy_combined_category_data())

    data = ps.read_settings(str(path))

    statuses = {row["code"]: row for row in data["STATUSES"]}
    assert "100_БЗ" not in statuses
    assert [statuses[code]["payment"] for code in ("БЗ", "полон", "Інт")] == [None, None, None]
    assert all("100_БЗ" not in row.values() for row in data["PAYMENT_STATUS_OVERRIDES"])
    assert [(row["first"], row["second"], row["winner"]) for row in data["PAYMENT_STATUS_PRIORITY"]] == [
        ("БЗ", "Розп", "БЗ"), ("полон", "Розп", "полон"), ("Інт", "Розп", "Інт"), ("НОВ", "БЗВП", "НОВ"),
    ]
    groups = data["STATUS_GROUPS"]
    assert groups["PAYMENT_ABSENT_FROM_FILES_EXEMPT_STATUSES"] == ["БЗ", "полон", "Інт", "СЗЧ"]
    assert groups["PAYMENT_MISMATCH_COMPARABLE_STATUSES"][-3:] == ["БЗ", "полон", "Інт"]
    tables = ps.status_tables(data)
    assert "100_БЗ" not in tables["PAYMENT_STATUS_CONVERSIONS"].values()
    assert "100_БЗ" not in tables["STATUS_COLORS"]


def test_load_settings_migrates_legacy_data_json_once_and_removes_it(tmp_path, capsys):
    legacy = tmp_path / "data.json"
    legacy.write_text(json.dumps(_data(), ensure_ascii=False), encoding="utf-8")
    settings_path = tmp_path / sb.SETTINGS_FILE_NAME

    assert ps.load_settings(str(settings_path), str(legacy)) == ps.with_default_statuses(_data())
    assert settings_path.exists()
    assert not legacy.exists()  # книга збіглася з data.json - він більше не потрібен
    assert "без втрат, data.json видалено" in capsys.readouterr().out

    assert ps.load_settings(str(settings_path), str(legacy)) == ps.with_default_statuses(_data())


def test_legacy_data_json_stays_when_the_workbook_differs(tmp_path, monkeypatch, capsys):
    """Якщо книга, прочитана назад, у чомусь не збіглася з data.json, він
    лишається, а користувач бачить, які розділи перевірити."""
    legacy = tmp_path / "data.json"
    legacy.write_text(json.dumps(_data(), ensure_ascii=False), encoding="utf-8")
    real_read = ps.read_settings
    monkeypatch.setattr(ps, "read_settings", lambda path: {**real_read(path), "EXCLUDE_NAMES": []})

    ps.load_settings(str(tmp_path / sb.SETTINGS_FILE_NAME), str(legacy))

    assert legacy.exists()
    assert "не все збіглося: EXCLUDE_NAMES" in capsys.readouterr().out


def test_unused_and_equivalent_legacy_values_are_not_differences():
    data = _data(company_sections={"SEQUENCE": ["альфа", "бета"], "MANAGEMENT": ["епсилон"]})
    data["groups"]["REPORTS_SIGNAL_GROUP_NAME"] = ""
    # Колишні записи "Ліміт категорії 100" з днями й кольором і колишній
    # спільний ліміт днів: у книзі лишаються лише ПІБ, а ліміту немає.
    data["EXCLUDE_NAMES"] = [{"name": _FIRST, "days": 30, "color": False}, {"name": _SECOND, "days": None, "color": "FF0000"}]
    data["CONST_PAYMENT_CATEGORY_100_MAX_DAYS"] = 27
    data["IGNORE_LISTS"]["TREATMENT_JOURNAL"][0]["period"] = "31.10.2026 - 30.11.2026"

    assert ps.migration_differences(data, ps.with_default_statuses(_data())) == []


def test_load_settings_without_workbook_or_legacy_file_explains_what_to_do(tmp_path):
    with pytest.raises(SystemExit, match="generate_sample.py"):
        ps.load_settings(str(tmp_path / sb.SETTINGS_FILE_NAME), str(tmp_path / "data.json"))


def test_load_settings_turns_a_workbook_error_into_a_readable_exit(tmp_path):
    path = _write(tmp_path)
    workbook = load_workbook(path)
    del workbook[ps.GENERAL_BOOK_SHEET]
    workbook.save(path)

    with pytest.raises(SystemExit, match='У книзі налаштувань помилка:\n.*немає таблиці "Загальні"'):
        ps.load_settings(str(path))


def _red_lines(output):
    """Рядки, надруковані червоним (sb.stop): усе між кодом червоного й
    скиданням кольору."""
    start, end = "\x1b[31m", "\x1b[0m"
    assert start in output, output
    return output.split(start, 1)[1].split(end, 1)[0].splitlines()


def test_settings_stop_ends_with_code_1_and_its_text_is_printed_once_in_red(capsys):
    """Реальний випадок: SystemExit з текстом Python друкував білим, а
    червоним лаунчер писав лише "Програма завершилась з помилкою" - людина,
    яка читає тільки червоне, не знала, що робити. Тепер пояснення з кроками -
    червоним, а сам SystemExit лише з кодом 1 (Python тексту вдруге не друкує)."""
    stop = sb.stop("Щось не так.", ("Перший крок.", "Другий крок."))

    assert isinstance(stop, SystemExit) and stop.code == 1
    assert _red_lines(capsys.readouterr().out) == [
        "ПОМИЛКА В НАЛАШТУВАННЯХ - програму зупинено.", "Щось не так.", "Що зробити:",
        "  1. Перший крок.", "  2. Другий крок.",
    ]
    assert str(stop).splitlines()[1] == "Щось не так."


def test_old_data_json_without_a_required_value_says_what_to_fill_in_and_where(tmp_path, capsys):
    """Реальний випадок: у старому data.json не було обов'язкового значення
    (тоді - "Ліміт днів категорії 100", якого тепер немає) - книгу записано,
    а прочитати не вдалося. Червоним: що це за параметр, що вписати, де
    (аркуш, рядок, колонка) і кроки. data.json лишається; наступний запуск
    каже те саме, доки значення не вписано, а після цього все працює."""
    legacy = tmp_path / "data.json"
    old = _data()
    del old["INFORMATION_UNIT_KEEP_FILE_NAME"]
    legacy.write_text(json.dumps(old, ensure_ascii=False), encoding="utf-8")
    settings_path = tmp_path / sb.SETTINGS_FILE_NAME

    with pytest.raises(SystemExit) as stopped:
        ps.load_settings(str(settings_path), str(legacy))

    assert stopped.value.code == 1
    red = "\n".join(_red_lines(capsys.readouterr().out))
    for expected in ("перенесено", 'аркуш "Загальні"', 'колонка "Значення"', '"Файл БЧС, який не видаляти"',
                     "Що вписати: Файл resources/information_unit", f"1. Відкрийте {settings_path} в Excel.",
                     "3. Збережіть файл, закрийте Excel і запустіть програму ще раз."):
        assert expected in red
    assert legacy.exists() and settings_path.exists()

    with pytest.raises(SystemExit, match='У книзі налаштувань помилка:\n.*"Файл БЧС, який не видаляти"'):
        ps.load_settings(str(settings_path), str(legacy))

    ps.write_settings(str(settings_path), _data())  # користувач вписав значення
    assert ps.load_settings(str(settings_path), str(legacy))["INFORMATION_UNIT_KEEP_FILE_NAME"] == "Підрозділ 9.xlsx"


def test_unreadable_data_json_says_how_to_fix_it(tmp_path, capsys):
    legacy = tmp_path / "data.json"
    legacy.write_text("{не json", encoding="utf-8")

    with pytest.raises(SystemExit, match="Не вдалося перенести"):
        ps.load_settings(str(tmp_path / sb.SETTINGS_FILE_NAME), str(legacy))

    assert any("Виправте" in line and "generate_sample.py" in line for line in _red_lines(capsys.readouterr().out))


def test_invalid_value_found_by_constants_is_explained_in_red(tmp_path, capsys):
    """Помилку значення, яку знаходить constants.py під час імпорту (текст
    починається з назви книги), - червоним з кроками, а не трасуванням.
    Інші ValueError - як були."""
    settings_path = tmp_path / sb.SETTINGS_FILE_NAME
    with pytest.raises(SystemExit) as stopped:
        with ps.stop_on_invalid_settings(str(settings_path)):
            raise ValueError(f"{ps.source_of('IGNORE_LISTS')}: період '31.02.2026' - очікується \"дд.мм.рррр\".")

    assert stopped.value.code == 1
    red = _red_lines(capsys.readouterr().out)
    assert red[1] == "У книзі налаштувань помилка:" and red[2].startswith(sb.SETTINGS_FILE_NAME)
    assert f"  1. Відкрийте {settings_path} в Excel." in red

    with pytest.raises(ValueError, match="інша помилка"):
        with ps.stop_on_invalid_settings(str(settings_path)):
            raise ValueError("інша помилка")


def test_source_of_names_the_sheet_and_keeps_the_key():
    assert ps.source_of("EXCLUDE_NAMES") == (
        'НАЛАШТУВАННЯ.xlsx, аркуш "Люди", таблиця "Не входять у мінімум на 30" (EXCLUDE_NAMES)'
    )
    assert ps.source_of("SYNTHETIC") == "НАЛАШТУВАННЯ.xlsx (SYNTHETIC)"


def test_book_labels_match_the_kinds_known_to_constants():
    import constants
    from content.mismatch_workbook import PAYMENT_RULES_SHEET_TITLE, UNIT_REPORTS_SHEET_TITLE, UNIT_SCHEDULES_SHEET_TITLE

    assert [key for key, _label in ps.BOOKS] == list(constants.IGNORE_LIST_KEYS)
    assert [label for _key, label in ps.ADDON_BOOKS] == [
        constants.ADDON_BOOK_KINDS[kind] for kind in constants.ADDON_IGNORE_LIST_KEYS.values()
    ]
    # Звірки підрозділів і перевірку виплат названо так, як їхні аркуші в mis_match.xlsx.
    assert ps.UNIT_CHECKS == ((constants.UNIT_REPORTS_IGNORE_KEY, UNIT_REPORTS_SHEET_TITLE),
                              (constants.UNIT_SCHEDULES_IGNORE_KEY, UNIT_SCHEDULES_SHEET_TITLE),
                              (constants.PAYMENT_RULES_IGNORE_KEY, PAYMENT_RULES_SHEET_TITLE))


def test_workbook_has_titles_instructions_and_colored_tabs(tmp_path):
    workbook = load_workbook(_write(tmp_path))
    instructions = workbook[sb.INSTRUCTIONS_SHEET]
    links = {cell.value: cell.hyperlink.location for row in instructions.iter_rows() for cell in row if cell.hyperlink}

    assert workbook.sheetnames == [sb.INSTRUCTIONS_SHEET, *(sheet for sheet, *_rest in ps.BOOK_SHEETS)]
    assert len(workbook.sheetnames) <= 7
    assert all(sheet.sheet_state == "visible" for sheet in workbook.worksheets)
    assert all(workbook[name].sheet_properties.tabColor is not None for name in workbook.sheetnames)
    # Кожна таблиця - смуга "■ назва" на своєму аркуші, посилання з "Інструкції" веде саме на неї.
    for sheet_name, table in ps.BOOK_TABLES:
        sheet = workbook[sheet_name]
        band_row = next(row for row in range(1, sheet.max_row + 1) if sheet.cell(row=row, column=1).value == sb.section_band_text(table))
        assert links[f"{sheet_name} > {table}"] == f"'{sheet_name}'!A{band_row}"
    people = workbook[ps.PEOPLE_BOOK_SHEET]
    assert people.cell(row=sb.TITLE_ROW, column=1).value.startswith("Люди")
    review, headers, _rows = _locate(workbook, ps.REVIEW_SHEET, "ПІБ")
    assert sorted(headers, key=headers.get) == [column.header for column in ps.REVIEW_COLUMNS]
    general, headers, rows = _locate(workbook, ps.GENERAL_SHEET, sb.KEY_HEADER)
    labels = {general.cell(row=row, column=headers[sb.KEY_HEADER]).value: general.cell(row=row, column=headers[sb.LABEL_HEADER]).value
              for row in rows}
    assert labels["SHORT_UNIT_BATTALION"] == "Батальйон (скорочено)"


def test_tables_of_one_sheet_line_up_their_columns(tmp_path):
    """У таблиць аркуша спільні колонки аркуша: "ПІБ" - скрізь перша, тож
    вузькі колонки не розтягуються; широка колонка займає кілька колонок
    аркуша (об'єднані клітинки) і не розширює вузьку колонку сусідньої таблиці."""
    from utils import status_rules as sr

    workbook = load_workbook(_write(tmp_path))
    for table in (ps.REVIEW_SHEET, ps.IGNORE_SHEET, ps.ON_30_EXCLUDED_SHEET, ps.ABSENT_SHEET):
        assert _locate(workbook, table, "ПІБ")[1]["ПІБ"] == 1
    people = workbook[ps.PEOPLE_BOOK_SHEET]
    assert people.column_dimensions["B"].width < 25  # "Дата", "Книга" - не ширина ПІБ
    reports = workbook[sr.REPORTS_BOOK_SHEET]
    _sheet, headers, rows = _locate(workbook, sr.SENTENCES_SHEET, "Шаблон речення")
    assert (headers["Шаблон речення"], headers["Статус"]) == (1, 5)  # шаблон - на чотири колонки аркуша
    assert f"A{rows[0]}:D{rows[0]}" in {str(merged) for merged in reports.merged_cells.ranges}
    assert reports.column_dimensions["A"].width < 30  # колонка "Статус" таблиці конфліктів - не 86


def test_header_row_is_found_after_rows_were_inserted_above_it(tmp_path):
    """Користувач вставив рядок над заголовками таблиці й щось у ньому написав -
    заголовки шукаються самі."""
    path = _write(tmp_path)
    workbook = sb.load_editable(str(path))
    sheet, _headers, rows = _locate(workbook, ps.ABSENT_SHEET, "ПІБ")
    sheet.insert_rows(rows[0] - 1)
    sheet.cell(row=rows[0] - 1, column=1).value = "мої нотатки"
    workbook.save(path)

    assert ps.read_settings(str(path))["EXCLUDE_ABSENT_FROM_INFORMATION_UNIT"] == [_SECOND]


def test_old_layout_with_headers_in_the_first_row_is_still_read(tmp_path):
    """Книга, записана до оформлення (аркуш на таблицю, заголовки - у першому рядку), читається так само."""
    path = _write_former_layout(tmp_path / sb.SETTINGS_FILE_NAME)
    workbook = load_workbook(path)
    sheet = workbook[ps.SUBDIVISIONS_SHEET]
    for merged in list(sheet.merged_cells.ranges):
        sheet.unmerge_cells(str(merged))
    sheet.delete_rows(1, sb.HEADER_ROW - 1)
    workbook.save(path)

    assert ps.read_settings(str(path))["company_sections"] == {"SEQUENCE": ["альфа", "бета"]}


# --- статуси: значення, колір (заливка клітинки) і виплата ------------------------


def _statuses(path):
    return {row["status"]: row for row in ps.read_settings(str(path))["STATUSES"]}


def test_status_sheets_hold_the_former_constants_exactly(tmp_path):
    """Аркуші "Статуси", "Заміни для виплат", "Пріоритет статусів" нової книги дають
    рівно ті словники, що колись жили в constants.py (utils/default_statuses.py)."""
    from utils import default_statuses as ds

    tables = ps.status_tables(ps.read_settings(str(_write(tmp_path))))

    assert tables["STATUS_COLORS"] == ds.STATUS_COLORS
    assert tables["PAYMENT_STATUS_CONVERSIONS"] == ds.PAYMENT_STATUS_CONVERSIONS
    assert tables["PAYMENT_STATUS_OVERRIDES"] == ds.PAYMENT_STATUS_OVERRIDES
    assert tables["PAYMENT_STATUS_FALLBACKS"] == ds.PAYMENT_STATUS_FALLBACKS
    assert tables["PAYMENT_STATUS_PRIORITY"] == ds.PAYMENT_STATUS_PRIORITY
    assert all(tables["STATUS_MEANINGS"][status] == meaning for status, meaning in ds.STATUS_MEANINGS.items())
    assert 100 in tables["STATUS_COLORS"] and "100" not in tables["STATUS_COLORS"]  # категорія - числом, як у клітинці


def test_default_statuses_use_the_same_anchor_statuses_as_constants():
    import constants
    from utils import default_statuses as ds

    assert (ds.DEFAULT_STATUS, ds.TRANSFER_TO_BRIGADE_STATUS, ds.TRANSFER_TO_OTHER_UNIT_STATUS) == (
        constants.DEFAULT_STATUS, constants.TRANSFER_TO_BRIGADE_STATUS, constants.TRANSFER_TO_OTHER_UNIT_STATUS,
    )


def test_status_color_is_the_fill_the_user_picked(tmp_path):
    """Колір статусу - сама заливка клітинки "Колір": і код RGB, і колір теми з
    відтінком (верхні рядки палітри Excel), і вписаний текстом код."""
    from openpyxl.styles import PatternFill
    from openpyxl.styles.colors import Color

    path = _write(tmp_path)
    workbook = load_workbook(path)
    sheet, headers, data_rows = _locate(workbook, ps.STATUSES_SHEET, "Статус")
    status_column, color_column = headers["Статус"], headers["Колір"]
    rows = {sheet.cell(row=row, column=status_column).value: row for row in data_rows}
    sheet.cell(row=rows["ВП"], column=color_column).fill = PatternFill("solid", start_color="FF00AA11", end_color="FF00AA11")
    sheet.cell(row=rows["ШП"], column=color_column).fill = PatternFill("solid", fgColor=Color(theme=5, tint=0.5999938962981048))
    sheet.cell(row=rows["СЗЧ"], column=color_column).fill = PatternFill(fill_type=None)
    sheet.cell(row=rows["ВД"], column=color_column).fill = PatternFill(fill_type=None)
    sheet.cell(row=rows["ВД"], column=color_column).value = "#ffc000"
    workbook.save(path)

    statuses = _statuses(path)

    assert statuses["ВП"]["color"] == "FF00AA11"
    assert statuses["ШП"]["color"] == "FFE6B9B8"  # accent2 (C0504D) теми книги, світліше на 60%
    assert statuses["СЗЧ"]["color"] is None  # без заливки - клітинка в ОБЛІК лишається білою
    assert statuses["ВД"]["color"] == "FFFFC000"
    assert ps.status_tables(ps.read_settings(str(path)))["STATUS_COLORS"]["ВП"] == "FF00AA11"


def test_user_changes_payment_and_adds_a_status(tmp_path):
    path = _write(tmp_path)
    workbook = sb.load_editable(str(path))
    sheet, headers, rows = _locate(workbook, ps.STATUSES_SHEET, "Статус")
    row = next(row for row in rows if sheet.cell(row=row, column=headers["Статус"]).value == "ППД")
    sheet.cell(row=row, column=headers["Записати завжди"]).value = 30
    new_row = _empty_row(sheet, headers, rows)
    sheet.cell(row=new_row, column=headers["Статус"]).value = "НОВИЙ"
    sheet.cell(row=new_row, column=headers["Записати завжди"]).value = "10_МЕД"
    workbook.save(path)

    tables = ps.status_tables(ps.read_settings(str(path)))

    assert tables["PAYMENT_STATUS_CONVERSIONS"]["ППД"] == 30
    assert tables["PAYMENT_STATUS_CONVERSIONS"]["НОВИЙ"] == "10_МЕД"


def test_duplicate_status_is_an_error(tmp_path):
    path = _write(tmp_path)
    _set_cells(path, ps.STATUSES_SHEET, "Статус", {"Статус": "вп"}, row_index=None)

    with pytest.raises(sb.SettingsError, match='аркуш "Статуси", таблиця "Статуси", рядок \\d+, колонка "Статус": такий рядок уже є'):
        ps.read_settings(str(path))


def test_priority_winner_must_be_one_of_the_pair(tmp_path):
    path = _write(tmp_path)
    _set_cells(path, ps.PRIORITY_SHEET, "Перемагає", {"Перемагає": "ВП"})

    with pytest.raises(sb.SettingsError, match="має бути один з двох статусів рядка"):
        ps.read_settings(str(path))


def test_workbook_without_status_sheets_gets_them_with_the_defaults(tmp_path, capsys):
    """Книга, створена до появи таблиць статусів (і до кількох таблиць на
    аркуші): load_settings один раз переписує її в теперішній вигляд - ті самі
    дані й стандартні статуси; копія колишньої книги лишається поруч."""
    path = _write_former_layout(tmp_path / sb.SETTINGS_FILE_NAME,
                                skip=(ps.STATUSES_SHEET, ps.OVERRIDES_SHEET, ps.PRIORITY_SHEET))
    assert ps.read_settings(str(path))["STATUSES"] is None

    data = ps.load_settings(str(path))

    assert data == ps.with_default_statuses(_data())
    assert "переведено на новий вигляд" in capsys.readouterr().out
    assert load_workbook(path).sheetnames == [sb.INSTRUCTIONS_SHEET, *(sheet for sheet, *_rest in ps.BOOK_SHEETS)]
    assert ps.read_settings(str(path)) == data
    assert ps.STATUSES_SHEET not in load_workbook(tmp_path / "НАЛАШТУВАННЯ (до оновлення).xlsx").sheetnames

    ps.load_settings(str(path))  # уже в теперішньому вигляді - більше не переписується

    assert "новий вигляд" not in capsys.readouterr().out


def test_status_sheets_stay_missing_without_harm_when_the_workbook_is_locked(tmp_path, monkeypatch, capsys):
    path = _write_former_layout(tmp_path / sb.SETTINGS_FILE_NAME, skip=(ps.PRIORITY_SHEET,))
    before = path.read_bytes()

    def locked(*_args):
        raise sb.SettingsError("файл відкритий в Excel")

    monkeypatch.setattr(ps, "write_settings", locked)

    data = ps.load_settings(str(path))

    assert data["PAYMENT_STATUS_PRIORITY"] == ps.with_default_statuses({})["PAYMENT_STATUS_PRIORITY"]
    assert "спробую при наступному запуску" in capsys.readouterr().out
    assert path.read_bytes() == before


def _rename_status(path, code, name):
    workbook = sb.load_editable(str(path))
    sheet, headers, rows = _locate(workbook, ps.STATUSES_SHEET, "Код")
    row = next(row for row in rows if sb.cell_text(sheet.cell(row=row, column=headers["Код"]).value) == str(code))
    sheet.cell(row=row, column=headers["Статус"]).value = name
    sb.save_workbook(workbook, str(path))
    return row


def test_renamed_status_keeps_its_code_for_the_rules(tmp_path):
    """Користувач перейменував статус: правила програми (кольори, виплати,
    заміни) далі знають його за кодом, а назва - лише в STATUS_NAMES."""
    path = _write(tmp_path)
    _rename_status(path, "ЛМР", "Медрота")
    _rename_status(path, "10_МЕД", "10 мед")

    tables = ps.status_tables(ps.read_settings(str(path)))

    assert tables["STATUS_NAMES"] == {"ЛМР": "Медрота", "10_МЕД": "10 мед"}
    assert "ЛМР" in tables["STATUS_COLORS"] and "Медрота" not in tables["STATUS_COLORS"]
    assert tables["PAYMENT_STATUS_CONVERSIONS"]["ЛМР"] == "10_МЕД"
    assert tables["PAYMENT_STATUS_OVERRIDES"]["РВЗ"]["ЛМР"] == "10_МЕД"


def test_status_may_be_named_by_its_new_name_on_the_other_sheets(tmp_path):
    path = _write(tmp_path)
    _rename_status(path, "ЗВФН", "Без навантажень")
    _set_cells(path, ps.OVERRIDES_SHEET, "Записати",
               {"Статус в ОБЛІК": "ВД", "Подає підрозділ": "без навантажень", "Записати": "Без навантажень"}, row_index=None)

    overrides = ps.status_tables(ps.read_settings(str(path)))["PAYMENT_STATUS_OVERRIDES"]

    assert overrides["ВД"]["ЗВФН"] == "ЗВФН"


def test_status_name_may_not_be_another_status_code(tmp_path):
    path = _write(tmp_path)
    row = _rename_status(path, "ВПС", "ВП")

    with pytest.raises(sb.SettingsError, match=f'рядок {row}, колонка "Статус": назва "ВП" - це код статусу з рядка'):
        ps.read_settings(str(path))


def test_payment_category_numbers_are_not_renamed(tmp_path):
    path = _write(tmp_path)
    _rename_status(path, 100, "сто")

    with pytest.raises(sb.SettingsError, match="категорію виплати 100 не перейменовують"):
        ps.read_settings(str(path))


def test_status_rows_added_without_a_code_use_their_name(tmp_path):
    path = _write(tmp_path)
    _set_cells(path, ps.STATUSES_SHEET, "Статус", {"Статус": "НОВИЙ"}, row_index=None)

    statuses = _statuses(path)

    assert statuses["НОВИЙ"]["code"] == "НОВИЙ"
    assert ps.status_tables(ps.read_settings(str(path)))["STATUS_NAMES"] == {}


def _use_status_names(monkeypatch, names):
    """Перейменування для модулів табеля - як після constants.STATUS_NAMES з книги."""
    import content.status_names as status_names

    monkeypatch.setattr(status_names, "_DISPLAY", dict(names))
    monkeypatch.setattr(status_names, "_CODES", {status_names._norm(name): code for code, name in names.items()})
    return status_names


def test_status_names_translate_both_ways(monkeypatch):
    status_names = _use_status_names(monkeypatch, {"ЛМР": "Медрота", "ВП": "Відп"})

    assert [status_names.to_code(value) for value in ("медрота ", "ЛМР", "ВП", "Відп", 100, None)] == [
        "ЛМР", "ЛМР", "ВП", "ВП", 100, None,
    ]
    assert [status_names.to_display(value) for value in ("ЛМР", "ВП/ВПС", "ШП", 30)] == ["Медрота", "Відп/ВПС", "ШП", 30]


def test_timesheet_works_with_codes_and_writes_the_new_names(tmp_path, monkeypatch):
    """ОБЛІК.xlsx з новою назвою статусу: у пам'яті - код (на нього посилаються
    правила), у збереженому файлі - знову назва."""
    _use_status_names(monkeypatch, {"ВП": "Відп"})
    from content.oblik_timesheet import Timesheet

    source = tmp_path / "ОБЛІК.xlsx"
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Табель"
    sheet.append(["ПІБ", datetime(2026, 11, 1), datetime(2026, 11, 2), datetime(2026, 11, 3)])
    sheet.append([_FIRST, "Відп", "ВП", "ШП"])
    workbook.save(source)

    timesheet = Timesheet(str(source), "Табель")
    assert [timesheet.ws.cell(row=2, column=col).value for col, _day in timesheet.date_columns] == ["ВП", "ВП", "ШП"]

    output = tmp_path / "out.xlsx"
    timesheet.save(str(output))

    saved = load_workbook(output)["Табель"]
    assert [saved.cell(row=2, column=col).value for col in (2, 3, 4)] == ["Відп", "Відп", "ШП"]
    assert timesheet.ws.cell(row=2, column=2).value == "ВП"  # у пам'яті - знову код


def test_information_unit_values_with_the_new_name_become_codes(monkeypatch):
    _use_status_names(monkeypatch, {"ЛМР": "Медрота"})
    from content.information_unit_reader import _clean_cell_value

    assert [_clean_cell_value(value) for value in (" Медрота ", "ЛМР", "100", "ШП")] == ["ЛМР", "ЛМР", 100, "ШП"]


# --- правила статусів (колишні константи constants.py) ----------------------------


def _rules(path, special_group="група"):
    return ps.status_rules(ps.read_settings(str(path)), special_group, "<маркер>")


def test_rule_sheets_hold_the_former_constants_exactly(tmp_path):
    """Аркуші правил нової книги дають рівно ті значення, що колись були в
    constants.py (тепер - стандартні значення в utils/default_statuses.py)."""
    from utils import default_statuses as ds
    from utils import status_rules as sr

    rules = _rules(_write(tmp_path))

    for name in ("DEFAULT_STATUS", "AFTER_HOURS_ARRIVAL_STATUS", "VLK_STATUS", "ROZP_STATUS", "ADDON_LONG_TREATMENT_STATUS",
                 "TRANSFER_TO_BRIGADE_STATUS", "TRANSFER_TO_OTHER_UNIT_STATUS", "LEGACY_TRANSFER_STATUS", "LEAVE_STATUSES",
                 "STATUSES_OVER_ROZP", "PAYMENT_DUTY_CATEGORIES", "PAYMENT_MISMATCH_COMPARABLE_STATUSES",
                 "PAYMENT_ABSENT_FROM_FILES_EXEMPT_STATUSES", "ADDON_NOT_RETURNED_AFTER_SZCH_STATUSES",
                 "ADDON_ARRIVAL_DAY_STATUSES", "ADDON_ARRIVAL_DAY_SHEETS", "ADDON_NON_COMBAT_TREATMENT_STATUS",
                 "ADDON_KILLED_WITHOUT_CERTIFICATE_STATUS", "ADDON_TREATMENT_JOURNAL_STATUS",
                 "ADDON_AFTER_CAPTIVITY_TREATMENT_STATUS", "ADDON_ONE_OF_STATUSES",
                 "STATUS_CONFLICT_PAID_BY_DEFAULT", "STATUS_CONFLICT_PRIORITY_EXEMPT", "IGNORED_TABLE_HEADING_KEYWORDS",
                 "ADDON_REQUIRED_SHEETS", "ADDON_TRACKED_STATUSES", "ADDON_TABLE_PRIORITY_STATUSES",
                 "ADDON_NESTED_STATUSES", "ADDON_TRAINING_JOURNAL_SHEETS"):
        assert rules[name] == getattr(ds, name), name
    assert rules["STATUS_HEADING_RULES"] == {
        keyword.replace("{спецгрупа}", "група"): "<маркер>" if status == ds.TRANSFER_HEADING_MARKER else status
        for keyword, status in ds.STATUS_HEADING_RULES.items()
    }
    assert list(rules["STATUS_HEADING_RULES"]) == [keyword.replace("{спецгрупа}", "група") for keyword in ds.STATUS_HEADING_RULES]
    assert rules["STATUS_CONFLICT_OVERRIDES"] == {frozenset(pair): winner for pair, winner in ds.STATUS_CONFLICT_OVERRIDES.items()}
    assert rules["ADDON_EQUIVALENT_STATUS_GROUPS"] == tuple(frozenset(group) for group in ds.ADDON_EQUIVALENT_STATUS_GROUPS)
    assert [(pattern.pattern, status) for pattern, status in rules["FREEFORM_STATUS_PATTERNS"]] == [
        (sr.compile_sentence(pattern, date_prefix).pattern, status) for (pattern, date_prefix), status in ds.FREEFORM_STATUS_PATTERNS
    ]


def test_rule_values_match_the_names_constants_keep_in_code():
    """Значення, які лишились у constants.py (не статуси), - ті самі, що й у
    стандартних правилах."""
    import constants
    from utils import default_statuses as ds
    from utils import status_rules as sr

    assert ds.ADDON_JOURNAL_OWN_UNIT == constants.ADDON_JOURNAL_OWN_UNIT
    # ОБЛІК ППП у таблиці "Звірка з addons" не задається (її статуси - група
    # "ОБЛІК ППП: має бути запис"), решта книг - ті самі.
    assert {**sr.ADDON_BOOK_LABELS, constants.ADDON_PPP_KIND: sr.PPP_BOOK_LABEL} == constants.ADDON_BOOK_KINDS
    assert (sr.TRANSFER_HEADING, sr.IGNORED_HEADING, sr.SPECIAL_GROUP_PLACEHOLDER) == (
        ds.TRANSFER_HEADING_MARKER, ds.IGNORED_HEADING_MARKER, ds._SPECIAL_GROUP_NAME,
    )


def _set_group(path, key, value):
    from utils import status_rules as sr

    workbook = sb.load_editable(str(path))
    sheet, headers, rows = _locate(workbook, sr.GROUPS_SHEET, sb.KEY_HEADER)
    row = next(row for row in rows if sheet.cell(row=row, column=headers[sb.KEY_HEADER]).value == key)
    sheet.cell(row=row, column=headers[sb.VALUE_HEADER]).value = value
    sb.save_workbook(workbook, str(path))
    return row


def test_rules_follow_the_workbook_and_understand_new_status_names(tmp_path):
    from utils import status_rules as sr

    path = _write(tmp_path)
    _rename_status(path, "ВП", "Відпустка")
    _set_group(path, "LEAVE_STATUSES", "Відпустка, ВПС, ВПСЗ")
    _set_cells(path, sr.HEADINGS_SHEET, "Слова в заголовку",
               {"Слова в заголовку": "у декретну відпустку", "Статус": "відпустка"}, row_index=None)

    rules = _rules(path)

    assert rules["LEAVE_STATUSES"] == ("ВП", "ВПС", "ВПСЗ")  # нова назва - той самий код
    assert rules["STATUS_HEADING_RULES"]["у декретну відпустку"] == "ВП"


def test_single_status_group_must_have_exactly_one_status(tmp_path):
    path = _write(tmp_path)
    row = _set_group(path, "DEFAULT_STATUS", "РВЗ, ВП")

    with pytest.raises(sb.SettingsError, match=f'рядок {row}, колонка "Значення": "Статус за замовчуванням" - має бути рівно один'):
        ps.read_settings(str(path))


def test_broken_sentence_pattern_names_its_row(tmp_path):
    from utils import status_rules as sr

    path = _write(tmp_path)
    row = _set_cells(path, sr.SENTENCES_SHEET, "Шаблон речення", {"Шаблон речення": "вибув(у"})

    with pytest.raises(sb.SettingsError,
                       match=f'"Рапорти", таблиця "Речення рапорту", рядок {row}, колонка "Шаблон речення": помилка в шаблоні'):
        ps.read_settings(str(path))


def test_ppp_statuses_are_a_group_with_a_rule_for_each(tmp_path):
    """Рішення користувача 08.12.2026: з ОБЛІК ППП звіряються Задув., Аршт,
    СЗЧ, БЗ, БПШП і ВПБП - стандартна група "ОБЛІК ППП: має бути запис"."""
    path = _write(tmp_path)

    assert ps.read_settings(str(path))["STATUS_GROUPS"]["ADDON_PPP_STATUSES"] == list(default_statuses.ADDON_PPP_STATUSES)
    assert _rules(path)["ADDON_PPP_RULES"] == {
        "Задув.": "alcohol", "Аршт": "arrest", "СЗЧ": "szch", "БЗ": "missing", "БПШП": "combat", "ВПБП": "combat",
    }


@pytest.mark.parametrize("value", ["задув, СЗЧ", "Задув., сзч."])
def test_ppp_group_statuses_are_known_however_they_are_written(tmp_path, value):
    path = _write(tmp_path)
    _set_group(path, "ADDON_PPP_STATUSES", value)

    assert _rules(path)["ADDON_PPP_RULES"] == {"Задув.": "alcohol", "СЗЧ": "szch"}


def test_empty_ppp_group_turns_the_check_off(tmp_path):
    path = _write(tmp_path)
    _set_group(path, "ADDON_PPP_STATUSES", None)

    assert _rules(path)["ADDON_PPP_RULES"] == {}


def test_ppp_group_status_without_a_rule_is_an_error(tmp_path):
    """Для статусу без правила звіряти нема з чим - зупинка з поясненням, а не
    тихо пропущений статус."""
    path = _write(tmp_path)
    _set_group(path, "ADDON_PPP_STATUSES", "СЗЧ, ВП")

    with pytest.raises(sb.SettingsError) as error:
        _rules(path)

    assert str(error.value) == (
        'НАЛАШТУВАННЯ.xlsx, аркуш "Статуси", таблиця "Групи статусів", рядок "ОБЛІК ППП: має бути запис": для '
        "статусу 'ВП' немає правила звірки з книгою ОБЛІК ППП - можна: Задув., Аршт, СЗЧ, БЗ, БПШП, ВПБП."
    )


def test_ppp_is_a_book_of_the_ignore_list(tmp_path):
    path = _write(tmp_path)
    _set_cells(path, ps.IGNORE_SHEET, "Звірка", {"Звірка": "ОБЛІК ППП"})

    assert ps.read_settings(str(path))["IGNORE_LISTS"]["PPP"] == [{"period": "31.10.2026", "name": _FIRST}]


def test_payment_check_groups_follow_the_workbook(tmp_path):
    """Перевірка ОБЛІК для виплат (рішення користувача 22.12.2026): стандартні
    групи - лікування (ШП ... ВЛК) і 10 тис. (10, 10_МЕД); користувач може
    змінити (назва статусу - той самий код) чи очистити групу - перевірки
    тоді немає."""
    path = _write(tmp_path)

    rules = _rules(path)
    assert rules["PAYMENT_LONG_TREATMENT_STATUSES"] == default_statuses.PAYMENT_LONG_TREATMENT_STATUSES
    assert rules["PAYMENT_POSITION_REQUIRED_VALUES"] == (10, "10_МЕД")

    _set_group(path, "PAYMENT_LONG_TREATMENT_STATUSES", "шп, БПШП")
    _set_group(path, "PAYMENT_POSITION_REQUIRED_VALUES", None)

    rules = _rules(path)
    assert rules["PAYMENT_LONG_TREATMENT_STATUSES"] == ("ШП", "БПШП")
    assert rules["PAYMENT_POSITION_REQUIRED_VALUES"] == ()


def test_payment_rules_sheet_is_a_check_of_the_ignore_list(tmp_path):
    path = _write(tmp_path)
    _set_cells(path, ps.IGNORE_SHEET, "Звірка", {"Звірка": "Виплати - посада і ВЛК"})

    assert ps.read_settings(str(path))["IGNORE_LISTS"]["PAYMENT_RULES"] == [{"period": "31.10.2026", "name": _FIRST}]


def test_ppp_in_the_addons_table_points_to_its_group(tmp_path):
    """ОБЛІК ППП - книга подій без періодів: її статуси задає група, а не
    таблиця "Звірка з addons", - помилка каже, де саме."""
    path = _write(tmp_path)
    _set_cells(path, sr.ADDONS_SHEET, "Аркуш книги", {"Книга": "ОБЛІК ППП"})

    with pytest.raises(sb.SettingsError) as error:
        ps.read_settings(str(path))

    assert "невідома книга 'ОБЛІК ППП'" in str(error.value)
    assert str(error.value).endswith(
        'Статуси, які звіряються з ОБЛІК ППП, - у таблиці "Групи статусів", рядок "ОБЛІК ППП: має бути запис".'
    )


def test_missing_rule_sheets_are_added_with_the_defaults(tmp_path):
    from utils import status_rules as sr

    path = _write_former_layout(tmp_path / sb.SETTINGS_FILE_NAME, skip=(sr.HEADINGS_SHEET, sr.ADDONS_SHEET))

    data = ps.load_settings(str(path))

    assert data == ps.with_default_statuses(_data())
    with sb.open_for_reading(str(path)) as workbook:
        assert sb.has_table(workbook, sr.REPORTS_BOOK_SHEET, sr.HEADINGS_SHEET)
        assert sb.has_table(workbook, sr.ADDONS_BOOK_SHEET, sr.ADDONS_SHEET)


def test_older_workbook_is_switched_to_the_current_layout_once(tmp_path, capsys):
    """Книга, де кожна таблиця мала власний аркуш (рідкісні - приховані):
    читається так само, а load_settings один раз переписує її в теперішній
    вигляд - кілька таблиць на аркуші, без прихованих аркушів, дані ті самі."""
    from utils import status_rules as sr

    path = _write_former_layout(tmp_path / sb.SETTINGS_FILE_NAME, hidden=(sr.GROUPS_SHEET, sr.SENTENCES_SHEET))
    before = ps.read_settings(str(path))

    data = ps.load_settings(str(path))

    assert data == before == ps.with_default_statuses(_data())
    assert "переведено на новий вигляд" in capsys.readouterr().out
    reopened = load_workbook(path)
    assert reopened.sheetnames == [sb.INSTRUCTIONS_SHEET, *(sheet for sheet, *_rest in ps.BOOK_SHEETS)]
    assert all(sheet.sheet_state == "visible" for sheet in reopened.worksheets)
    assert ps.read_settings(str(path)) == before
    assert (tmp_path / "НАЛАШТУВАННЯ (до оновлення).xlsx").exists()


def test_backup_of_an_earlier_upgrade_is_never_overwritten(tmp_path):
    path = _write_former_layout(tmp_path / sb.SETTINGS_FILE_NAME)
    earlier = tmp_path / "НАЛАШТУВАННЯ (до оновлення).xlsx"
    earlier.write_bytes(b"earlier backup")

    ps.load_settings(str(path))

    assert earlier.read_bytes() == b"earlier backup"
    assert len(load_workbook(tmp_path / "НАЛАШТУВАННЯ (до оновлення 2).xlsx").sheetnames) > 7


def _rename_band(path, title, new_text):
    """Смуга "■ title" (будь-який аркуш) -> new_text, як це робить користувач в Excel."""
    workbook = load_workbook(path)
    for sheet in workbook.worksheets:
        for (cell,) in sheet.iter_rows(min_col=1, max_col=1):
            if cell.value == sb.section_band_text(title):
                cell.value = new_text
                workbook.save(path)
                return
    raise AssertionError(f"немає смуги {title}")


def test_table_title_with_an_added_explanation_is_still_found(tmp_path):
    """Реальний випадок: користувач дописав до назви "■ Не подаються в БЧС"
    пояснення "і не повино бути error_mis_statuses". Програма таблиці не
    бачила: людину з неї показувало в error_mis_statuses.xlsx, а книгу, як
    "старого вигляду", переписувало без цих людей - вони лишались лише в
    копії "(до оновлення)". Тепер таблиця знаходиться, книга лишається як є."""
    path = _write(tmp_path)
    _rename_band(path, ps.ABSENT_SHEET, f"{sb.section_band_text(ps.ABSENT_SHEET)} і не повино бути error_mis_statuses")
    before = path.read_bytes()

    data = ps.load_settings(str(path))

    assert data["EXCLUDE_ABSENT_FROM_INFORMATION_UNIT"] == [_SECOND]
    assert sb.missing_tables(str(path), ps.BOOK_TABLES) == [] and sb.unknown_bands(str(path), ps.BOOK_TABLES) == []
    assert path.read_bytes() == before
    assert [item.name for item in tmp_path.iterdir()] == [sb.SETTINGS_FILE_NAME]


def test_band_is_matched_by_the_whole_title_and_only_one_candidate():
    """Дописане пояснення - лише після цілої назви (далі не літера й не
    цифра); точна назва важить більше; дві смуги з дописаним - жодна."""
    wanted = "не подаються в бчс"
    assert sb._band_row({"не подаються в бчс і не повино бути error_mis_statuses": 3}, wanted) == 3
    assert sb._band_row({"не подаються в бчс: довготривале лікування": 3}, wanted) == 3
    assert sb._band_row({"не подаються в бчсх": 3}, wanted) is None
    assert sb._band_row({"загальні тексти рапорту": 2, "загальні": 9}, "загальні") == 9
    assert sb._band_row({"загальні 1": 2, "загальні 2": 9}, "загальні") is None


def test_renamed_table_stops_with_what_to_do_and_the_book_is_not_rewritten(tmp_path, capsys):
    """Назву змінено так, що таблицю не впізнати: колись книгу переписувало
    без неї, і її дані зникали. Тепер - зупинка з червоним поясненням, що
    виправити; книга та сама, копії "(до оновлення)" немає."""
    path = _write(tmp_path)
    _rename_band(path, ps.ABSENT_SHEET, "■ Люди без файлів БЧС")
    before = path.read_bytes()

    with pytest.raises(SystemExit) as stopped:
        ps.load_settings(str(path))

    assert stopped.value.code == 1
    red = "\n".join(_red_lines(capsys.readouterr().out))
    for expected in ('аркуш "Люди"', 'немає таблиці "■ Не подаються в БЧС"', 'є таблиця "■ Люди без файлів БЧС"',
                     'Поверніть таблиці назву "■ Не подаються в БЧС"'):
        assert expected in red
    assert path.read_bytes() == before
    assert [item.name for item in tmp_path.iterdir()] == [sb.SETTINGS_FILE_NAME]


def test_own_table_on_another_sheet_keeps_the_book_as_it_is(tmp_path, capsys):
    """Власна таблиця користувача ("■ Мої нотатки") при переписуванні книги
    зникла б: книга лишається як є, червоне попередження, а таблиці, яких
    бракує на інших аркушах, поки стандартні."""
    path = _write(tmp_path)
    workbook = load_workbook(path)
    sheet = workbook[ps.GENERAL_BOOK_SHEET]
    sheet.cell(row=sheet.max_row + 2, column=1, value="■ Мої нотатки")
    workbook.save(path)

    assert sb.unknown_bands(str(path), ps.BOOK_TABLES) == [(ps.GENERAL_BOOK_SHEET, "■ Мої нотатки")]
    assert sb.check_before_rewrite(str(path), [("Статуси", "Групи статусів")],
                                   sb.unknown_bands(str(path), ps.BOOK_TABLES)) is False
    assert 'вигляд книги не оновлено - таблиці "■ Мої нотатки"' in capsys.readouterr().out
    assert sb.check_before_rewrite(str(path), [("Статуси", "Групи статусів")], []) is True


def test_unreadable_rewrite_brings_the_former_workbook_back(tmp_path, monkeypatch, capsys):
    path = _write_former_layout(tmp_path / sb.SETTINGS_FILE_NAME)
    before = path.read_bytes()
    real_read = ps.read_settings
    calls = []

    def read_settings(target):
        calls.append(target)
        if len(calls) == 2:  # книга, щойно переписана в новий вигляд
            raise sb.SettingsError("зіпсовано")
        return real_read(target)

    monkeypatch.setattr(ps, "read_settings", read_settings)

    data = ps.load_settings(str(path))

    assert "колишню повернуто" in capsys.readouterr().out
    assert path.read_bytes() == before
    assert data == ps.with_default_statuses(_data())


def test_equivalent_statuses_say_where_each_group_comes_from(tmp_path):
    from utils import status_rules as sr

    sheet, headers, rows = _locate(load_workbook(_write(tmp_path)), sr.EQUIVALENT_SHEET, "Статуси")
    notes = {
        sheet.cell(row=row, column=headers["Статуси"]).value: sheet.cell(row=row, column=headers[sr.EQUIVALENT_NOTE_HEADER]).value
        for row in rows if sheet.cell(row=row, column=headers["Статуси"]).value
    }

    assert notes["ЗВІЛЬНЕНИЙ, Звіль, Звіль."].startswith("book61, аркуш «Алф2»")
    assert all(notes.values())  # у кожної стандартної групи є довідка


def test_equivalent_sheet_without_the_reference_column_gets_it(tmp_path, capsys):
    """Аркуш "Рівнозначні статуси", записаний до появи довідки: при переписуванні
    книги в теперішній вигляд стандартні групи отримують довідку, решта - як були."""
    from utils import status_rules as sr

    path = _write_former_layout(tmp_path / sb.SETTINGS_FILE_NAME)
    workbook = sb.load_editable(str(path))
    del workbook[sr.EQUIVALENT_SHEET]
    sb.write_table(workbook, sr.EQUIVALENT_SHEET, sr.EQUIVALENT_COLUMNS[:1],
                   [{"statuses": ["БПШП", "ВПБП"]}, {"statuses": ["Свій", "Інший"]}])
    sb.save_workbook(workbook, str(path))

    data = ps.load_settings(str(path))

    assert data["EQUIVALENT_STATUSES"][0]["note"].startswith("book61, аркуш «ШП»")
    assert data["EQUIVALENT_STATUSES"][1] == {"statuses": ["Свій", "Інший"], "note": ""}
    assert "переведено на новий вигляд" in capsys.readouterr().out
    assert ps.read_settings(str(path))["EQUIVALENT_STATUSES"] == data["EQUIVALENT_STATUSES"]


def test_status_value_keeps_numbers_as_numbers():
    assert [ps.status_value(raw) for raw in (100, "100", " 10_МЕД ", "", None)] == [100, 100, "10_МЕД", None, None]


# --- settings_book: розбір значень і запис у наявну книгу ---------------------


@pytest.mark.parametrize("raw, expected", [
    (5, 5), (5.0, 5), ("05", 5), ("попередній", sb.PREVIOUS_MONTH_DAY), ("Попер.", sb.PREVIOUS_MONTH_DAY),
    (0, sb.PREVIOUS_MONTH_DAY), (None, None),
])
def test_day_values(raw, expected):
    assert sb.parse_value(raw, sb.DAY, "місце") == expected


@pytest.mark.parametrize("raw", [32, "завтра", 1.5])
def test_bad_day_values(raw):
    with pytest.raises(sb.SettingsError, match="місце: очікується день місяця"):
        sb.parse_value(raw, sb.DAY, "місце")


@pytest.mark.parametrize("raw, expected", [
    ("Так", True), ("так ", True), (True, True), (1, True), ("Ні", False), (False, False), ("-", False), (None, "типово"),
])
def test_bool_values(raw, expected):
    assert sb.parse_value(raw, sb.BOOL, "місце", default="типово") == expected


def test_bad_bool_value():
    with pytest.raises(sb.SettingsError, match='очікується "Так" або "Ні"'):
        sb.parse_value("може", sb.BOOL, "місце")


@pytest.mark.parametrize("raw, expected", [
    (350, "350"), (350.0, "350"), (" 350 ", "350"), (datetime(2026, 11, 5), "05.11.2026"), ("а\r\nб", "а\nб"), (None, ""),
])
def test_text_values(raw, expected):
    assert sb.parse_value(raw, sb.TEXT, "місце") == expected


def test_lines_and_lists():
    assert sb.parse_value("перший\n\n другий ", sb.LINES, "місце") == ["перший", "другий"]
    assert sb.parse_value("А0000, А0001; А0002", sb.LIST, "місце") == ["А0000", "А0001", "А0002"]


def test_text_starting_with_equals_is_not_a_formula(tmp_path):
    workbook = sb.new_workbook()
    columns = (sb.Column("text", "Текст"),)
    sb.write_table(workbook, "Аркуш", columns, [{"text": "=1+1"}])
    path = tmp_path / "book.xlsx"
    sb.save_workbook(workbook, str(path))

    with sb.open_for_reading(str(path)) as reopened:
        assert sb.read_rows(reopened, "Аркуш", columns) == [(sb.FIRST_DATA_ROW, {"text": "=1+1"})]


def test_update_table_cells_writes_only_the_given_fields_and_reports_missing_rows(tmp_path):
    columns = (sb.Column("day", "День", sb.DAY), sb.Column("bat", "БР бат", sb.NUMBER_TEXT), sb.Column("ref", "Посилання"))
    workbook = sb.new_workbook()
    sb.write_table(workbook, "Номери", columns, [
        {"day": sb.PREVIOUS_MONTH_DAY, "bat": "1", "ref": "старе"},
        {"day": 1, "bat": "", "ref": "лишається"},
    ])
    path = tmp_path / "book.xlsx"
    sb.save_workbook(workbook, str(path))

    missing = sb.update_table_cells(str(path), "Номери", columns[0], columns[1:], {
        1: {"bat": "350"}, sb.PREVIOUS_MONTH_DAY: {"bat": "", "ref": "нове"}, 31: {"bat": "9"},
    })

    assert missing == {31}
    with sb.open_for_reading(str(path)) as reopened:
        assert sb.read_rows(reopened, "Номери", columns) == [
            (sb.FIRST_DATA_ROW, {"day": sb.PREVIOUS_MONTH_DAY, "bat": "", "ref": "нове"}),
            (sb.FIRST_DATA_ROW + 1, {"day": 1, "bat": "350", "ref": "лишається"}),
        ]
    # Номер - числом, як його вписала б людина.
    assert load_workbook(path)["Номери"].cell(row=sb.FIRST_DATA_ROW + 1, column=2).value == 350


def test_reading_releases_the_file_at_once(tmp_path):
    """Прочитана книга одразу закрита: інакше на Windows запис у неї в тому
    самому запуску (номери документів) бачив би файл зайнятим і просив би
    закрити Excel. Збирач сміття вимкнено - він міг би закрити файл випадково."""
    path = _write(tmp_path)
    gc.disable()
    try:
        ps.read_settings(str(path))
        sb.save_workbook(_one_sheet_workbook(), str(path))  # заміна файлу на місці щойно прочитаного
    finally:
        gc.enable()


def test_save_workbook_asks_to_close_a_locked_file(tmp_path, monkeypatch):
    def locked(*_args):
        raise PermissionError("locked")

    monkeypatch.setattr(sb.os, "replace", locked)

    with pytest.raises(sb.SettingsError, match="Закрийте його"):
        sb.save_workbook(_one_sheet_workbook(), str(tmp_path / "book.xlsx"))
    assert list(tmp_path.iterdir()) == []  # тимчасовий файл прибрано


def _one_sheet_workbook():
    workbook = sb.new_workbook()
    workbook.create_sheet("Аркуш")
    return workbook
