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
    REVIEW_SHEET_TITLE,
    UNIT_REPORTS_SHEET_TITLE,
    drop_own_sheets,
    open_report_book,
    owns_addon,
    owns_cross_check,
    owns_title,
    save_report_book,
)
from content.review_sheet import write_review_sheet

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

    assert load_workbook(path).sheetnames == ["Розбіжності БЧС", "Розбіжності Відомість", "book61"]


def test_rewriting_one_check_replaces_only_its_sheets(tmp_path):
    path = str(tmp_path / "mis_match.xlsx")
    pmc.write_mismatch_report(_payment_records(), path)
    amc.write_addon_mismatch_report(_addon_records("book61"), [], path)

    # Друга звірка з addons - інша книга: старий аркуш book61 зникає, аркуш
    # звірки з БЧС лишається як був.
    amc.write_addon_mismatch_report(_addon_records("cvs"), [], path)
    wb = load_workbook(path)

    assert wb.sheetnames == ["Розбіжності БЧС", "cvs"]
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

    assert load_workbook(path).sheetnames == ["book61", "між собою - book61", "між собою - cvs"]

    # Нова звірка з addons не прибирає аркушів "між собою".
    amc.write_addon_mismatch_report(_addon_records("journal"), [], path)
    assert load_workbook(path).sheetnames == ["між собою - book61", "між собою - cvs", "journal"]


def test_file_opens_on_the_first_check_sheet_and_review_sheets_come_last(tmp_path):
    """Аркуша "Зміст" немає (рішення користувача 29.12.2026): відкривається
    перший аркуш звірки, вибраний лише він, а ручна перевірка - в кінці."""
    path = str(tmp_path / "mis_match.xlsx")
    wb = open_report_book(path, owns_title(REVIEW_SHEET_TITLE))
    wb.create_sheet(REVIEW_SHEET_TITLE)["A1"] = "записи"
    save_report_book(wb, path)

    pmc.write_mismatch_report(_payment_records(), path)
    amc.write_addon_mismatch_report(_addon_records("book61"), [], path)

    wb = load_workbook(path)
    assert wb.sheetnames == ["Розбіжності БЧС", "book61", REVIEW_SHEET_TITLE]
    assert wb.active.title == "Розбіжності БЧС"
    assert [ws.sheet_view.tabSelected for ws in wb.worksheets] == [True, False, False]


def _values(path):
    """{аркуш: рядки значень} разом з прихованими значеннями об'єднаних клітинок
    (read-only openpyxl, на відміну від звичайного, їх не відкидає)."""
    workbook = load_workbook(path, read_only=True)
    try:
        return {ws.title: list(ws.iter_rows(values_only=True)) for ws in workbook.worksheets}
    finally:
        workbook.close()


def test_every_sheet_has_a_filter_that_keeps_both_rows_of_a_person(tmp_path):
    """Прохання користувача 30.12.2026: "включи фільтер". Фільтр - на шапці
    головної таблиці кожного аркуша. У людини з двома рядками (Табель і файл)
    ПІБ і підрозділ лежать в обох, тож відбір за ними не ховає рядок файлу - і
    після того, як інша звірка переписала книгу."""
    path = str(tmp_path / "mis_match.xlsx")
    unmapped = [{"pib_raw": "ТРЕТІЙ Третій Третій", "alf2_status": "самостріл", "roster_pidrozdil": "Підрозділ3"}]
    review = [{"reason": "Дві дати в рядку.", "pib_raw": _PERSON, "report_date": date(2026, 9, 30)}]
    pmc.write_mismatch_report(_payment_records(), path)
    rvs.write_schedule_mismatch_report(_schedule_records(), path)
    write_review_sheet(REVIEW_SHEET_TITLE, review, path)
    acc.write_addon_conflicts_report(_conflicts(), path)
    amc.write_addon_mismatch_report(_addon_records(), unmapped, path)

    filters = {ws.title: ws.auto_filter.ref for ws in load_workbook(path).worksheets}

    assert filters == {
        "Розбіжності БЧС": "A1:I3", "Розбіжності Відомість": "A1:F3", "між собою - book61": "A3:M4",
        "між собою - cvs": "A3:M4", "book61": "A1:E3", "Застереження": "A1:D2", REVIEW_SHEET_TITLE: "A6:F7",
    }
    # Після цього книгу переписали ще кілька звірок - значення в обох рядках лишились.
    rows = _values(path)
    for title, column in (("Розбіжності БЧС", 5), ("Розбіжності Відомість", 5), ("book61", 3)):
        assert [row[column - 1] for row in rows[title][1:3]] == [_PERSON, _PERSON], title
    assert [row[1] for row in rows["book61"][1:3]] == ["Підрозділ1", "Підрозділ1"]
    # Видно, як і було, одне значення: клітинки лишаються об'єднаними, а там,
    # де сторони кажуть різне, - два різні значення.
    assert "E2:E3" in [str(merged) for merged in load_workbook(path)["Розбіжності БЧС"].merged_cells.ranges]
    assert [row[5] for row in rows["Розбіжності Відомість"][1:3]] == ["роп", "воп"]


def test_sheet_with_only_the_rank_table_filters_that_table(tmp_path):
    """Таблиці за датами на аркуші книги немає - фільтр на шапці наступної
    таблиці (під її назвою)."""
    path = str(tmp_path / "mis_match.xlsx")
    rank = {"source_file": "book61", "roster_pidrozdil": "Підрозділ1", "roster_pib_raw": _PERSON,
            "roster_rank": "солдат", "addon_rank": "сержант"}

    amc.write_addon_mismatch_report([], [], path, rank_mismatches=[rank])

    assert load_workbook(path)["book61"].auto_filter.ref == "A2:E3"


def test_owners_split_sheet_titles():
    assert owns_title("Розбіжності БЧС")("розбіжності бчс")
    assert not owns_addon("Розбіжності БЧС")
    assert not owns_addon(UNIT_REPORTS_SHEET_TITLE)
    assert not owns_addon("між собою - book61")
    assert owns_cross_check("між собою - book61")
    assert owns_addon("book61") and owns_addon("Застереження")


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
