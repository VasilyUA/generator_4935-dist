"""Один файл розбіжностей mis_match.xlsx: кожна звірка пише свої аркуші, а
чужі не чіпає (рішення користувача 15.12.2026)."""

import os
from datetime import date

import pytest
from openpyxl import load_workbook

import content.addon_cross_checker as acc
import content.addon_mismatch_checker as amc
import content.payment_mismatch_checker as pmc
import content.rop_vop_statement as rvs
from content.mismatch_workbook import (
    CONTENTS_SHEET_TITLE,
    UNIT_REPORTS_SHEET_TITLE,
    drop_own_sheets,
    open_report_book,
    owns_addon,
    owns_cross_check,
    owns_title,
    save_report_book,
)

_PERSON = "ПЕРШИЙ Перший Перший"


def _payment_records():
    return [{
        "file_name": "файл1.xlsx", "roster_pib_raw": _PERSON, "file_pib_raw": _PERSON,
        "roster_pidrozdil": "Підрозділ1", "roster_posada": "Посада1", "roster_zvannya": "сержант",
        "file_pidrozdil": "Підрозділ1", "file_posada": "Посада1", "file_zvannya": "сержант",
        "dates": {date(2026, 9, 30): ("РВЗ", 100)},
    }]


def _schedule_records():
    return [{
        "roster_posada": "Посада1", "schedule_posada": "Посада1",
        "roster_zvannya": "сержант", "schedule_zvannya": "сержант",
        "roster_pib_raw": _PERSON, "schedule_pib_raw": _PERSON, "pidrozdil": None,
        "dates": {date(2026, 9, 30): ("роп", "воп")},
        "full_days": {date(2026, 9, 30): ("роп", "воп")},
    }]


def _addon_records(source_file="book61"):
    return [{
        "source_file": source_file, "sources": [f"{source_file}: ППД"], "roster_pidrozdil": "Підрозділ1",
        "roster_pib_raw": _PERSON, "addon_pib_raw": _PERSON,
        "dates": {date(2026, 9, 30): ("РВЗ", "ППД")},
    }]


def _conflicts():
    period = (date(2026, 9, 1), date(2026, 9, 2))
    return [{
        "files": ("book61.xlsx", "cvs.xlsx"), "roster_pib_raw": _PERSON, "roster_pidrozdil": "Підрозділ1",
        "periods": [{"start": period[0], "end": period[1], "status_a": "ППД", "status_b": "ВЛК",
                     "sheet_a": "Аркуш1", "sheet_b": "Аркуш1", "period_a": period, "period_b": period}],
        "days": 2,
    }]


def test_all_checks_write_their_own_sheets_into_one_file(tmp_path):
    path = str(tmp_path / "mis_match.xlsx")

    assert pmc.write_mismatch_report(_payment_records(), path) == path
    assert rvs.write_schedule_mismatch_report(_schedule_records(), path) == path
    assert amc.write_addon_mismatch_report(_addon_records(), [], path) == path

    assert load_workbook(path).sheetnames == [CONTENTS_SHEET_TITLE, "Розбіжності БЧС", "Розбіжності Відомість",
                                              "book61"]


def test_rewriting_one_check_replaces_only_its_sheets(tmp_path):
    path = str(tmp_path / "mis_match.xlsx")
    pmc.write_mismatch_report(_payment_records(), path)
    amc.write_addon_mismatch_report(_addon_records("book61"), [], path)

    # Друга звірка з addons - інша книга: старий аркуш book61 зникає, аркуш
    # звірки з БЧС лишається як був.
    amc.write_addon_mismatch_report(_addon_records("cvs"), [], path)
    wb = load_workbook(path)

    assert wb.sheetnames == [CONTENTS_SHEET_TITLE, "Розбіжності БЧС", "cvs"]
    assert wb["Розбіжності БЧС"].max_row > 1


def test_check_without_mismatches_drops_its_old_sheets_and_keeps_the_rest(tmp_path):
    path = str(tmp_path / "mis_match.xlsx")
    pmc.write_mismatch_report(_payment_records(), path)
    rvs.write_schedule_mismatch_report(_schedule_records(), path)

    assert rvs.write_schedule_mismatch_report([], path) is None

    assert load_workbook(path).sheetnames == ["Розбіжності БЧС"]


def test_file_disappears_when_no_sheets_are_left(tmp_path):
    path = str(tmp_path / "mis_match.xlsx")
    pmc.write_mismatch_report(_payment_records(), path)

    assert pmc.write_mismatch_report([], path) is None

    assert not os.path.exists(path)


def test_check_without_mismatches_does_not_create_a_file(tmp_path):
    path = str(tmp_path / "mis_match.xlsx")

    assert amc.write_addon_mismatch_report([], [], path) is None
    assert acc.write_addon_conflicts_report([], path) is None

    assert not os.path.exists(path)


def test_cross_check_sheets_are_prefixed_and_kept_apart_from_addon_sheets(tmp_path):
    path = str(tmp_path / "mis_match.xlsx")
    amc.write_addon_mismatch_report(_addon_records("book61"), [], path)

    acc.write_addon_conflicts_report(_conflicts(), path, source_files=["book61.xlsx", "cvs.xlsx"])

    assert load_workbook(path).sheetnames == [CONTENTS_SHEET_TITLE, "book61", "між собою - book61",
                                              "між собою - cvs"]

    # Нова звірка з addons не прибирає аркушів "між собою" (і "Змісту" як
    # аркуша книги addons).
    amc.write_addon_mismatch_report(_addon_records("journal"), [], path)
    assert load_workbook(path).sheetnames == [CONTENTS_SHEET_TITLE, "між собою - book61", "між собою - cvs",
                                              "journal"]


def test_contents_sheet_explains_the_file_and_links_every_sheet(tmp_path):
    """Прохання користувача 22.12.2026 ("не розумію, в чому mis_match"):
    з двома й більше аркушами першим іде "Зміст" - він і відкривається, по
    рядку на кожен аркуш: назва-посилання, що перевірено, що робити."""
    path = str(tmp_path / "mis_match.xlsx")
    pmc.write_mismatch_report(_payment_records(), path)
    # Один аркуш - без "Змісту": він і так відкривається одразу.
    assert load_workbook(path).sheetnames == ["Розбіжності БЧС"]

    amc.write_addon_mismatch_report(_addon_records("book61"), [], path)
    acc.write_addon_conflicts_report(_conflicts(), path, source_files=["book61.xlsx", "cvs.xlsx"])

    wb = load_workbook(path)
    contents = wb[CONTENTS_SHEET_TITLE]
    assert wb.sheetnames[0] == CONTENTS_SHEET_TITLE and wb.active.title == CONTENTS_SHEET_TITLE
    assert [ws.sheet_view.tabSelected for ws in wb.worksheets] == [True, False, False, False, False]
    rows = [row for row in contents.iter_rows() if isinstance(row[0].value, int)]
    assert [(row[1].value, row[1].hyperlink.location) for row in rows] == [
        ("Розбіжності БЧС", "'Розбіжності БЧС'!A1"), ("book61", "'book61'!A1"),
        ("між собою - book61", "'між собою - book61'!A1"), ("між собою - cvs", "'між собою - cvs'!A1"),
    ]
    assert rows[0][2].value.startswith("ОБЛІК для виплат проти файлів БЧС")
    assert "книги «book61»" in str(rows[1][2].value) and "книга «cvs»" in str(rows[3][2].value)

    # Лишився один аркуш - "Змісту" вже немає.
    acc.write_addon_conflicts_report([], path)
    amc.write_addon_mismatch_report([], [], path)
    assert load_workbook(path).sheetnames == ["Розбіжності БЧС"]


def test_owners_split_sheet_titles():
    assert owns_title("Розбіжності БЧС")("розбіжності бчс")
    assert not owns_addon("Розбіжності БЧС")
    assert not owns_addon(UNIT_REPORTS_SHEET_TITLE)
    assert not owns_addon("між собою - book61")
    assert owns_cross_check("між собою - book61")
    assert owns_addon("book61") and owns_addon("Застереження")
    assert not owns_addon(CONTENTS_SHEET_TITLE)


def test_open_report_book_without_file_is_empty_and_save_without_sheets_returns_none(tmp_path):
    path = str(tmp_path / "mis_match.xlsx")
    wb = open_report_book(path, owns_addon)

    assert wb.sheetnames == []
    assert save_report_book(wb, path) is None
    assert drop_own_sheets(path, owns_addon) is None
    assert not os.path.exists(path)


def test_locked_file_gives_an_explanation(tmp_path, monkeypatch):
    path = str(tmp_path / "mis_match.xlsx")
    pmc.write_mismatch_report(_payment_records(), path)

    def locked(_path):
        raise PermissionError(13, "locked")

    monkeypatch.setattr(os, "remove", locked)
    with pytest.raises(PermissionError, match="відкритий в іншій програмі"):
        pmc.write_mismatch_report([], path)
