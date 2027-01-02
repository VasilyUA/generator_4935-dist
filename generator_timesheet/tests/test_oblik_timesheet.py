import unicodedata
import zipfile
from datetime import date, datetime, timedelta

import pytest
from openpyxl import Workbook, load_workbook
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import PatternFill
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.hyperlink import Hyperlink

import content.oblik_timesheet as ot
from constants import (
    AFTER_HOURS_ARRIVAL_STATUS,
    DEFAULT_STATUS,
    FREEFORM_STATUS_PATTERNS,
    STATUS_COLORS,
    STATUS_CONFLICT_OVERRIDES,
    STATUS_HEADING_RULES,
    TASK_COLUMN_NAME,
    TRANSFER_HEADING_MARKER,
    TRANSFER_STATUSES,
)


def _write_workbook(path, header, rows):
    wb = Workbook()
    ws = wb.worksheets[0]
    ws.title = "Табель"
    for col_idx, value in enumerate(header, start=1):
        ws.cell(row=1, column=col_idx, value=value)
    for row_idx, row_values in enumerate(rows, start=2):
        for col_idx, value in enumerate(row_values, start=1):
            ws.cell(row=row_idx, column=col_idx, value=value)
    wb.save(str(path))
    return str(path)


_HEADER = [
    "ПОСАДА", "ЗВАННЯ", "ПІБ",
    datetime(2026, 7, 31), datetime(2026, 8, 1), datetime(2026, 8, 2), datetime(2026, 8, 3),
    "ПІДСТАВИ",
]


@pytest.fixture
def base_workbook(tmp_path):
    return _write_workbook(tmp_path / "ОБЛІК.xlsx", _HEADER, [
        ["Посада1", "сержант", "ПЕРШИЙ Перший Перший", "РВЗ", None, None, None, ""],
        ["Посада2", "матрос", "ДРУГИЙ Другий Другий", "ВП", None, None, None, "якась підстава"],
    ])


def test_timesheet_detects_label_and_date_columns(base_workbook):
    sheet = ot.Timesheet(base_workbook, "Табель")

    assert sheet.label_columns["ПІБ"] == 3
    assert sheet.label_columns["ПОСАДА"] == 1
    assert [d for _, d in sheet.date_columns] == [date(2026, 7, 31), date(2026, 8, 1), date(2026, 8, 2), date(2026, 8, 3)]


def _add_text_custom_filters(path):
    """Автофільтр так, як його пише Excel: "(Непусті)" - notEqual " ", і
    "дорівнює <текст>" - openpyxl сам такий файл не записав би."""
    import zipfile

    with zipfile.ZipFile(path) as source:
        parts = {name: source.read(name) for name in source.namelist()}
    sheet_xml = parts["xl/worksheets/sheet1.xml"].decode("utf-8")
    parts["xl/worksheets/sheet1.xml"] = sheet_xml.replace("</sheetData>", (
        '</sheetData><autoFilter ref="A1:H3"><filterColumn colId="7"><customFilters>'
        '<customFilter operator="notEqual" val=" "/><customFilter operator="equal" val="ВП"/>'
        '</customFilters></filterColumn><filterColumn colId="3"><customFilters>'
        '<customFilter operator="greaterThan" val="30"/></customFilters></filterColumn></autoFilter>'
    ), 1).encode("utf-8")
    with zipfile.ZipFile(path, "w") as target:
        for name, data in parts.items():
            target.writestr(name, data)


def test_timesheet_opens_a_book_with_a_text_custom_filter_and_keeps_it(base_workbook, tmp_path):
    """Реальний випадок: фільтр на колонці Табеля в resources/ОБЛІК.xlsx -
    openpyxl 3.1.2 сам по собі відмовлявся відкривати книгу ("Value must be
    either numerical or a string containing a wildcard"), content/
    excel_compat.py - відкривається, фільтр зберігається як був."""
    _add_text_custom_filters(base_workbook)
    output_path = str(tmp_path / "out.xlsx")
    ot.Timesheet(base_workbook, "Табель").save(output_path)

    saved = ot.Timesheet(output_path, "Табель")
    text_filters, number_filters = (column.customFilters.customFilter for column in saved.ws.auto_filter.filterColumn)
    assert [(f.operator, f.val) for f in text_filters] == [("notEqual", " "), ("equal", "ВП")]
    assert [(f.operator, f.val) for f in number_filters] == [("greaterThan", 30.0)]


def test_timesheet_requires_pib_column(tmp_path):
    path = _write_workbook(tmp_path / "ОБЛІК.xlsx", ["ПОСАДА", datetime(2026, 8, 1)], [["Посада1", None]])
    with pytest.raises(ValueError, match="ПІБ"):
        ot.Timesheet(path, "Табель")


def test_timesheet_requires_at_least_one_date_column(tmp_path):
    path = _write_workbook(tmp_path / "ОБЛІК.xlsx", ["ПОСАДА", "ПІБ"], [["Посада1", "ПЕРШИЙ Перший Перший"]])
    with pytest.raises(ValueError, match="дати"):
        ot.Timesheet(path, "Табель")


def test_timesheet_reports_a_workbook_without_the_tabel_sheet(tmp_path):
    """Реальний випадок: для перевірки обрано книгу без аркуша "Табель"
    (напр. відомість з аркушем місяця) - зрозуміла ValueError, а не
    KeyError, що валив увесь скрипт (index.py ловить ValueError)."""
    wb = Workbook()
    wb.worksheets[0].title = "ЖОВТЕНЬ"
    path = str(tmp_path / "Відомість.xlsx")
    wb.save(path)

    with pytest.raises(ValueError, match="немає аркуша 'Табель'"):
        ot.Timesheet(path, "Табель")


def test_timesheet_reports_a_file_that_is_not_an_excel_workbook(tmp_path):
    path = tmp_path / "нотатки.txt"
    path.write_text("не книга", encoding="utf-8")

    with pytest.raises(ValueError, match="не книга Excel"):
        ot.Timesheet(str(path), "Табель")


def test_normalize_name_returns_empty_string_for_non_string_values():
    assert ot.normalize_name(None) == ""
    assert ot.normalize_name(12345) == ""


def test_apply_events_returns_early_without_any_report_dates(base_workbook):
    sheet = ot.Timesheet(base_workbook, "Табель")
    events = [{"pib_raw": "ПЕРШИЙ Перший Перший", "status": "ВП", "effective_date": date(2026, 8, 1)}]

    unresolved = ot.apply_events(sheet, events, report_dates=[])

    assert unresolved == []
    assert sheet.ws.cell(row=2, column=5).value is None  # нічого не заповнено - немає жодного рапорту


def test_person_rows_normalizes_pib(base_workbook):
    sheet = ot.Timesheet(base_workbook, "Табель")
    rows = sheet.person_rows()

    assert rows[ot.normalize_name("Перший Перший Перший")] == rows["ПЕРШИЙ ПЕРШИЙ ПЕРШИЙ"] == 2
    assert rows["ДРУГИЙ ДРУГИЙ ДРУГИЙ"] == 3


def test_person_rows_skips_a_row_without_a_name(base_workbook):
    """Рядок без ПІБ (напр. хвіст аркуша з окремим числом) не вважається людиною."""
    sheet = ot.Timesheet(base_workbook, "Табель")
    blank_name_row = sheet.ws.max_row + 1
    sheet.ws.cell(row=blank_name_row, column=5, value=10)

    rows = sheet.person_rows()

    assert ot.normalize_name("ПЕРШИЙ Перший Перший") in rows
    assert blank_name_row not in rows.values()


def test_apply_events_carries_status_forward_and_applies_change(base_workbook):
    sheet = ot.Timesheet(base_workbook, "Табель")
    events = [{"pib_raw": "ПЕРШИЙ Перший Перший", "status": "ВП", "effective_date": date(2026, 8, 2)}]

    unresolved = ot.apply_events(sheet, events, report_dates=[date(2026, 8, 1), date(2026, 8, 2)])

    assert unresolved == []
    row = 2  # ПЕРШИЙ
    assert sheet.ws.cell(row=row, column=5).value == "РВЗ"  # 01.08 - без подій, продовжує з базового 31.07
    assert sheet.ws.cell(row=row, column=6).value == "ВП"   # 02.08 - подія (останній рапорт)
    assert sheet.ws.cell(row=row, column=7).value is None  # 03.08 - після останнього рапорту, не займається
    # ПІДСТАВИ (позаду останньої колонки-дати) не займається взагалі - лишається тим, чим було для ДРУГОГО.
    assert sheet.ws.cell(row=3, column=8).value == "якась підстава"


def test_apply_events_adopts_a_manually_entered_status_within_the_report_range_as_a_new_anchor(base_workbook):
    """Реальний випадок: 31.07 - базовий "РВЗ",
    змінюється за рапортами як завжди, АЛЕ на 02.08 (дата В МЕЖАХ діапазону
    наявних рапортів - 01.08-03.08, а НЕ після нього) уже вручну вписано
    "БЗ", і жоден рапорт НЕ подає події САМЕ на цю дату - за рішенням користувача, цей вручну вписаний статус ВСЕ ОДНО стає новим "якорем"
    (як і подія з рапорту), а НЕ мовчки перезаписується carried-forward
    статусом ("РВЗ") - і ПРОДОВЖУЄТЬСЯ (forward-fill) далі (03.08), доки не
    трапиться подія з рапорту чи ще один вручну вписаний статус."""
    sheet = ot.Timesheet(base_workbook, "Табель")
    sheet.ws.cell(row=2, column=6, value="БЗ")  # ПЕРШИЙ, 02.08 - вручну вписано, В МЕЖАХ діапазону рапортів
    events = []

    unresolved = ot.apply_events(sheet, events, report_dates=[date(2026, 8, 1), date(2026, 8, 2), date(2026, 8, 3)])

    assert unresolved == []
    row = 2  # ПЕРШИЙ
    assert sheet.ws.cell(row=row, column=5).value == "РВЗ"  # 01.08 - продовжує базовий (подій немає)
    assert sheet.ws.cell(row=row, column=6).value == "БЗ"   # 02.08 - вручну вписаний якір (подій немає, НЕ перезаписано)
    assert sheet.ws.cell(row=row, column=7).value == "БЗ"   # 03.08 - продовжено від якоря (подій немає)


def test_apply_events_manually_entered_status_overrides_a_conflicting_report_event(base_workbook):
    """Рішення користувача (ЗМІНА попередньої поведінки) - якщо
    на ту САМУ дату resources/ОБЛІК.xlsx ВЖЕ має вручну вписаний статус,
    ВІДМІННИЙ від того, що дає подія з рапорту, - вручну вписаний статус
    МАЄ ВИЩИЙ ПРІОРИТЕТ і перемагає (реальний випадок: людина фактично
    прибула на постійний пункт дислокації, хоча рапорт каже лише загальне
    "прибув в район виконання завдань"). Рішення користувача: ПОВНІСТЮ МОВЧКИ, БЕЗ жодного запису на ручну перевірку (людина вже
    свідомо контролює це значення)."""
    sheet = ot.Timesheet(base_workbook, "Табель")
    sheet.ws.cell(row=2, column=6, value="БЗ")  # ПЕРШИЙ, 02.08 - вручну вписано
    events = [{"pib_raw": "ПЕРШИЙ Перший Перший", "status": "ВП", "effective_date": date(2026, 8, 2)}]

    unresolved = ot.apply_events(sheet, events, report_dates=[date(2026, 8, 1), date(2026, 8, 2)])

    assert unresolved == []
    assert sheet.ws.cell(row=2, column=6).value == "БЗ"  # вручну вписаний статус перемагає подію


def test_apply_events_manually_entered_ppd_overrides_default_status_report_event(base_workbook):
    """Реальний випадок, підтверджений користувачем: рапорт каже, що людина
    "прибула в район виконання завдань" (DEFAULT_STATUS) - типове,
    неточне формулювання, що трапляється в БАГАТЬОХ реальних рапортах - але
    користувач ВРУЧНУ вписав у resources/ОБЛІК.xlsx конкретніший "ППД" (людина
    фактично прибула на постійний пункт дислокації, чого сам текст рапорту
    не уточнює). Вручну вписаний "ППД" МАЄ перемогти, ПОВНІСТЮ МОВЧКИ."""
    sheet = ot.Timesheet(base_workbook, "Табель")
    sheet.ws.cell(row=2, column=6, value="ППД")  # ПЕРШИЙ, 02.08 - вручну вписано
    events = [{"pib_raw": "ПЕРШИЙ Перший Перший", "status": DEFAULT_STATUS, "effective_date": date(2026, 8, 2)}]

    unresolved = ot.apply_events(sheet, events, report_dates=[date(2026, 8, 1), date(2026, 8, 2)])

    assert unresolved == []
    assert sheet.ws.cell(row=2, column=6).value == "ППД"


def test_apply_events_manually_entered_status_carries_forward_after_overriding_an_event(base_workbook):
    """Вручну вписаний статус, що переміг подію з рапорту (тест вище), і
    ДАЛІ стає "якорем" - ПРОДОВЖУЄТЬСЯ у наступну (порожню) колонку-дату,
    той самий принцип "продовжує статус", що й для звичайних подій."""
    sheet = ot.Timesheet(base_workbook, "Табель")
    sheet.ws.cell(row=2, column=6, value="ППД")  # ПЕРШИЙ, 02.08 - вручну вписано
    events = [{"pib_raw": "ПЕРШИЙ Перший Перший", "status": DEFAULT_STATUS, "effective_date": date(2026, 8, 2)}]

    unresolved = ot.apply_events(sheet, events, report_dates=[date(2026, 8, 1), date(2026, 8, 2), date(2026, 8, 3)])

    assert unresolved == []
    assert sheet.ws.cell(row=2, column=6).value == "ППД"
    assert sheet.ws.cell(row=2, column=7).value == "ППД"  # 03.08 - продовжено


def test_apply_events_continues_a_manually_entered_status_after_the_last_report(base_workbook):
    """Реальний випадок: 31.07 - базовий "РВЗ",
    змінюється за рапортами як завжди, АЛЕ поза діапазоном наявних рапортів
    (тут - лише 01.08) хтось УЖЕ вручну вписав статус ("БЗ") у ПІЗНІШУ
    колонку (03.08, а не одразу наступну 02.08) - за рішенням користувача, цей статус ПРОДОВЖУЄТЬСЯ (forward-fill) у ВСІ НАСТУПНІ
    порожні колонки ПІСЛЯ нього (тут таких немає - 03.08 останній), а
    колонки МІЖ останнім рапортом і цим записом (02.08 - порожня, БЕЗ
    підтвердженого "якоря") лишаються порожніми, як і раніше."""
    sheet = ot.Timesheet(base_workbook, "Табель")
    sheet.ws.cell(row=2, column=7, value="БЗ")  # ПЕРШИЙ, 03.08 - вручну вписано наперед
    events = []

    unresolved = ot.apply_events(sheet, events, report_dates=[date(2026, 8, 1)])

    assert unresolved == []
    row = 2  # ПЕРШИЙ
    assert sheet.ws.cell(row=row, column=5).value == "РВЗ"  # 01.08 - продовжує базовий (останній рапорт)
    assert sheet.ws.cell(row=row, column=6).value is None   # 02.08 - поза рапортами, БЕЗ якоря - порожня
    assert sheet.ws.cell(row=row, column=7).value == "БЗ"   # 03.08 - вручну вписаний якір, лишається як є


def test_apply_events_continues_a_manually_entered_status_into_later_blank_columns(base_workbook):
    """Той самий принцип, що й тест вище, але з колонкою ПІСЛЯ якоря, яку є
    куди продовжувати - "БЗ", вписаний у 02.08 (одразу після останнього
    рапорту - 01.08), ПРОДОВЖУЄТЬСЯ (forward-fill) у 03.08 (порожню
    колонку), а не лишається ізольованим лише в одній клітинці."""
    sheet = ot.Timesheet(base_workbook, "Табель")
    sheet.ws.cell(row=2, column=6, value="БЗ")  # ПЕРШИЙ, 02.08 - вручну вписано
    events = []

    unresolved = ot.apply_events(sheet, events, report_dates=[date(2026, 8, 1)])

    assert unresolved == []
    row = 2  # ПЕРШИЙ
    assert sheet.ws.cell(row=row, column=5).value == "РВЗ"  # 01.08 - продовжує базовий (останній рапорт)
    assert sheet.ws.cell(row=row, column=6).value == "БЗ"   # 02.08 - вручну вписаний якір
    assert sheet.ws.cell(row=row, column=7).value == "БЗ"   # 03.08 - продовжено від якоря


def test_apply_events_colors_changed_cell_according_to_status_colors(base_workbook):
    sheet = ot.Timesheet(base_workbook, "Табель")
    events = [{"pib_raw": "ПЕРШИЙ Перший Перший", "status": "ШП", "effective_date": date(2026, 8, 1)}]

    ot.apply_events(sheet, events, report_dates=[date(2026, 8, 1)])

    cell = sheet.ws.cell(row=2, column=5)
    assert cell.value == "ШП"
    assert cell.fill.fgColor.rgb == STATUS_COLORS["ШП"]


def test_apply_events_forward_fills_tail_status_without_a_color_as_plain_value(base_workbook, monkeypatch):
    """Ручний статус ПІСЛЯ останнього рапорту, для якого немає кольору, продовжується
    як звичайне значення - без заливки і без падіння."""
    monkeypatch.setattr(ot, "_fill_for_status", lambda status: None)
    sheet = ot.Timesheet(base_workbook, "Табель")
    sheet.ws.cell(row=2, column=7, value="БЗ")  # ПЕРШИЙ, 03.08 - вручну вписано наперед

    unresolved = ot.apply_events(sheet, [], report_dates=[date(2026, 8, 1)])

    assert unresolved == []
    assert sheet.ws.cell(row=2, column=6).value is None  # 02.08 - поза рапортами, без якоря
    assert sheet.ws.cell(row=2, column=7).value == "БЗ"


def test_apply_events_colors_carried_forward_cell_too_not_only_changed_ones(base_workbook):
    """Колір застосовується для КОЖНОЇ заповненої клітинки, а не лише для тих,
    де БУЛА подія - клітина, що просто "продовжує" попередній статус (немає
    події на цю дату), теж має відповідний колір, інакше сітка виглядала б
    непослідовно (частина клітинок кольорова, частина - ні, хоча статус той
    самий текст)."""
    sheet = ot.Timesheet(base_workbook, "Табель")

    ot.apply_events(sheet, events=[], report_dates=[date(2026, 8, 1)])

    cell = sheet.ws.cell(row=2, column=5)
    assert cell.value == "РВЗ"
    assert cell.fill.fgColor.rgb == STATUS_COLORS[DEFAULT_STATUS]


def test_apply_events_colors_baseline_column_without_changing_its_value(base_workbook):
    """Базова (найперша) колонка-дата - ЄДИНА, значення якої apply_events
    НІКОЛИ не змінює (див. докстрінг apply_events), але користувач очікує, що
    її заливка все одно відповідатиме кольоровій гамі, як і решта рядка -
    інакше саме перша колонка виглядала б "забутою" серед пофарбованих
    сусідів."""
    sheet = ot.Timesheet(base_workbook, "Табель")

    ot.apply_events(sheet, events=[], report_dates=[date(2026, 8, 1)])

    baseline_cell = sheet.ws.cell(row=2, column=4)  # 31.07 - "РВЗ" у base_workbook
    assert baseline_cell.value == "РВЗ"  # значення НЕ змінилось
    assert baseline_cell.fill.fgColor.rgb == STATUS_COLORS[DEFAULT_STATUS]

    baseline_cell_vp = sheet.ws.cell(row=3, column=4)  # 31.07 - "ВП" у base_workbook (ДРУГИЙ)
    assert baseline_cell_vp.value == "ВП"
    assert baseline_cell_vp.fill.fgColor.rgb == STATUS_COLORS["ВП"]


def test_apply_events_leaves_unknown_baseline_status_uncolored(base_workbook):
    """Базова колонка з текстом, якого немає в STATUS_COLORS (напр. вручну
    введений статус, невідомий цій програмі) - лишається БЕЗ заливки, а не
    падає з помилкою й не отримує якийсь довільний колір за замовчуванням."""
    sheet = ot.Timesheet(base_workbook, "Табель")
    sheet.ws.cell(row=2, column=4, value="НЕВІДОМИЙ СТАТУС")

    ot.apply_events(sheet, events=[], report_dates=[date(2026, 8, 1)])

    baseline_cell = sheet.ws.cell(row=2, column=4)
    assert baseline_cell.value == "НЕВІДОМИЙ СТАТУС"
    assert baseline_cell.fill.fill_type is None


def test_apply_payment_values_colors_substituted_cell_with_the_categorys_own_color(base_workbook):
    """Рішення користувача: КОЖНА категорія виплати (число) має
    ВЛАСНИЙ, ВІДМІННИЙ від інших колір (STATUS_COLORS[100], НЕ зелений
    DEFAULT_STATUS для всіх чисел підряд) - щоб категорії було видно на
    очах, не лише читаючи текст."""
    sheet = ot.Timesheet(base_workbook, "Табель")
    sheet.ws.cell(row=2, column=4, value="ВП")
    sheet.ws.cell(row=2, column=5, value="РВЗ")
    payment_values = {(ot.normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 8, 1)): [100]}

    ot.apply_payment_values(sheet, payment_values)

    cell = sheet.ws.cell(row=2, column=5)
    assert cell.value == 100
    assert cell.fill.fgColor.rgb == STATUS_COLORS[100]


def test_apply_payment_values_colors_baseline_column_too(base_workbook):
    """apply_payment_values (на відміну від apply_events) підставляє
    категорію виплати і в БАЗОВУ (найпершу) колонку-дату - вона повинна
    отримати колір так само, як і решта, хоча apply_events її взагалі не
    торкається й ніколи не фарбує."""
    sheet = ot.Timesheet(base_workbook, "Табель")
    payment_values = {(ot.normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 7, 31)): [100]}

    ot.apply_payment_values(sheet, payment_values)

    cell = sheet.ws.cell(row=2, column=4)
    assert cell.value == 100
    assert cell.fill.fgColor.rgb == STATUS_COLORS[100]


def test_apply_payment_values_leaves_days_before_arrival_empty(base_workbook):
    """Реальний випадок 18.12.2026: за рапортом людина прибула 02.08 (ППД),
    а файл БЧС підрозділу подає ППД уже з 01.08 - ОБЛІК для виплат
    починався на день раніше за стройовий. Дні до першого статусу людини
    лишаються порожніми; людину без жодного статусу, як і раніше, заповнює
    information_unit."""
    sheet = ot.Timesheet(base_workbook, "Табель")
    for col_idx in (4, 5, 6, 7):
        sheet.ws.cell(row=2, column=col_idx).value = None
        sheet.ws.cell(row=3, column=col_idx).value = None
    sheet.ws.cell(row=2, column=6, value="ППД")
    sheet.ws.cell(row=2, column=7, value="ППД")
    first, second = ot.normalize_name("ПЕРШИЙ Перший Перший"), ot.normalize_name("ДРУГИЙ Другий Другий")
    payment_values = {(first, date(2026, 8, 1)): ["ППД"], (first, date(2026, 8, 2)): ["ППД"],
                      (second, date(2026, 8, 1)): ["ППД"]}

    ot.apply_payment_values(sheet, payment_values)

    assert [sheet.ws.cell(row=2, column=col).value for col in (4, 5, 6, 7)] == [None, None, 10, 10]
    assert sheet.ws.cell(row=2, column=5).fill.fill_type is None
    assert sheet.ws.cell(row=3, column=5).value == 10


def test_status_colors_cover_every_status_the_app_can_actually_produce():
    """Регресійний тест: якщо хтось додасть новий статус (новий рядок у
    STATUS_HEADING_RULES/FREEFORM_STATUS_PATTERNS/STATUS_CONFLICT_OVERRIDES),
    але забуде додати для нього колір - ОБЛІК.xlsx мовчки лишить цю клітинку
    без заливки замість помітної кольорової гами. Не помилка виконання (див.
    _fill_for_status - None просто не фарбує), але саме цей тест мав би про
    це попередити."""
    all_statuses = (
        {DEFAULT_STATUS}
        | (set(STATUS_HEADING_RULES.values()) - {TRANSFER_HEADING_MARKER})
        | set(TRANSFER_STATUSES)  # заголовок "Переведені:" дає один із них (за колонкою "Куди вибув")
        | {status for _, status in FREEFORM_STATUS_PATTERNS}
        | set(STATUS_CONFLICT_OVERRIDES.values())
    )

    assert all_statuses <= set(STATUS_COLORS)


@pytest.mark.parametrize("category", [10, 30, 70, 100, 170])
def test_status_colors_covers_every_payment_category(category):
    """Регресійний тест, дзеркальний до test_status_colors_cover_every_
    status_the_app_can_actually_produce - але для КАТЕГОРІЙ ВИПЛАТИ (числа,
    не текстові статуси): якщо хтось прибере колір для однієї з них,
    apply_payment_values мовчки лишить клітинку без заливки."""
    assert category in STATUS_COLORS


def test_status_colors_gives_every_payment_category_a_distinct_color():
    """Рішення користувача: КОЖНА категорія виплати має
    ВІДМІННИЙ від інших колір (не лише "якийсь" колір - вони мають РІЗНИТИСЬ
    між собою, інакше 30 і 100, напр., виглядали б однаково на очах)."""
    colors = [STATUS_COLORS[category] for category in (10, 30, 70, 100, 170)]

    assert len(set(colors)) == len(colors)


def test_apply_events_does_not_touch_dates_after_last_report(base_workbook):
    sheet = ot.Timesheet(base_workbook, "Табель")
    ot.apply_events(sheet, events=[], report_dates=[date(2026, 8, 1)])

    row = 2
    assert sheet.ws.cell(row=row, column=5).value == "РВЗ"  # 01.08 - в межах звіту, продовжено
    assert sheet.ws.cell(row=row, column=6).value is None  # 02.08 - після останнього рапорту, не займається
    assert sheet.ws.cell(row=row, column=7).value is None  # 03.08


def test_apply_events_reports_unknown_pib(base_workbook):
    sheet = ot.Timesheet(base_workbook, "Табель")
    events = [{"pib_raw": "НЕВІДОМИЙ Хтось Хтозна", "status": "ВП", "effective_date": date(2026, 8, 1)}]

    unresolved = ot.apply_events(sheet, events, report_dates=[date(2026, 8, 1)])

    assert len(unresolved) == 1
    assert "не знайдено" in unresolved[0]["reason"]
    assert "друкарська помилка" not in unresolved[0]["reason"]  # немає схожого написання в роcтері - без підказки


def test_apply_events_auto_applies_status_when_a_unique_similar_pib_exists(tmp_path):
    """Реальний випадок: рапорт написав ПІБ з переставленими літерами в
    прізвищі порівняно з роcтеровим написанням - за рішенням користувача, подія ВСЕ ОДНО ЗАСТОСОВУЄТЬСЯ до цього єдиного схожого
    кандидата (а не лишається лише підказкою), і ОДНОЧАСНО потрапляє в
    unresolved як ІНФОРМАЦІЙНИЙ запис (не потребує дії, лише для прозорості
    - щоб було видно, що й кого торкнулась автоматична корекція)."""
    path = _write_workbook(tmp_path / "ОБЛІК.xlsx", _HEADER, [
        ["Посада1", "сержант", "ЧОТИРНАДЦЯТИЙ Чотирнадцятий Чотирнадцятий", "РВЗ", None, None, None, ""],
    ])
    sheet = ot.Timesheet(path, "Табель")
    events = [{"pib_raw": "ЧОТИРНАЦДЯТИЙ Чотирнадцятий Чотирнадцятий", "status": "ВП", "effective_date": date(2026, 8, 1)}]

    unresolved = ot.apply_events(sheet, events, report_dates=[date(2026, 8, 1)])

    assert len(unresolved) == 1
    assert "не збігається буквально" in unresolved[0]["reason"]
    assert "друкарську помилку" in unresolved[0]["reason"]
    assert "ЧОТИРНАДЦЯТИЙ Чотирнадцятий Чотирнадцятий" in unresolved[0]["reason"]
    # Подія ЗАСТОСОВАНА до єдиного схожого роcтерового кандидата - "ВП", а
    # не просто перенесений базовий статус "РВЗ".
    assert sheet.ws.cell(row=2, column=5).value == "ВП"


def test_apply_events_does_not_auto_apply_when_multiple_similar_pib_exist(tmp_path):
    """Два роcтерові написання ОБИДВА достатньо схожі на ПІБ з рапорту -
    неоднозначно, яке з них мається на увазі, тож подія НЕ застосовується
    автоматично (краще нічого не застосувати, ніж застосувати до НЕ ТІЄЇ
    людини) - обидва роcтерові рядки лишаються на своєму базовому статусі."""
    path = _write_workbook(tmp_path / "ОБЛІК.xlsx", _HEADER, [
        ["Посада1", "сержант", "ЧОТИРНАДЦЯТИЙ Чотирнадцятий Чотирнадцятий", "РВЗ", None, None, None, ""],
        ["Посада2", "матрос", "ЧОТИРНАЦЯДТИЙ Чотирнадцятий Чотирнадцятий", "РВЗ", None, None, None, ""],
    ])
    sheet = ot.Timesheet(path, "Табель")
    events = [{"pib_raw": "ЧОТИРНАЦДЯТИЙ Чотирнадцятий Чотирнадцятий", "status": "ВП", "effective_date": date(2026, 8, 1)}]

    unresolved = ot.apply_events(sheet, events, report_dates=[date(2026, 8, 1)])

    assert len(unresolved) == 1
    assert "не знайдено" in unresolved[0]["reason"]
    assert "друкарська помилка" not in unresolved[0]["reason"]
    assert sheet.ws.cell(row=2, column=5).value == "РВЗ"
    assert sheet.ws.cell(row=3, column=5).value == "РВЗ"


def test_apply_events_does_not_auto_apply_when_similar_pib_has_a_different_surname(tmp_path):
    """Реальний випадок (баг): ДВІ РІЗНІ людини з ТИМ САМИМ ім'ям+по-батькові
    (поширене поєднання), але РІЗНИМИ прізвищами - ratio ЦІЛОГО ПІБ хибно
    перевищував поріг (спільна велика частина імені+по-батькові "переважує"
    різницю в прізвищі), хоча самі ПРІЗВИЩА - геть різні слова. Роcтер має
    лише "ДРУГИЙ" - рапорт помилково (чи через плутанину) згадує "ПЕРШИЙ" з
    тим самим ім'ям і по-батькові. Прізвища НЕ мають пройти поріг схожості
    окремо, тож подія НЕ застосовується автоматично - роcтерова людина
    лишається на своєму базовому статусі, а unresolved НЕ згадує "друкарську
    помилку" (як для справжньої одруку - див.
    test_apply_events_auto_applies_status_when_a_unique_similar_pib_exists)."""
    path = _write_workbook(tmp_path / "ОБЛІК.xlsx", _HEADER, [
        ["Посада1", "сержант", "ДРУГИЙ Чотирнадцятий Чотирнадцятий", "РВЗ", None, None, None, ""],
    ])
    sheet = ot.Timesheet(path, "Табель")
    events = [{"pib_raw": "ПЕРШИЙ Чотирнадцятий Чотирнадцятий", "status": "ВП", "effective_date": date(2026, 8, 1)}]

    unresolved = ot.apply_events(sheet, events, report_dates=[date(2026, 8, 1)])

    assert len(unresolved) == 1
    assert "не знайдено" in unresolved[0]["reason"]
    assert "друкарську помилку" not in unresolved[0]["reason"]
    assert sheet.ws.cell(row=2, column=5).value == "РВЗ"


def test_apply_events_silently_skips_date_before_the_earliest_column_when_it_confirms_the_baseline(base_workbook):
    """Реальний випадок: подія зі щоденного рапорту вказує дату, що передує
    ВЖЕ наявному в ОБЛІК.xlsx базовому стану (напр. "з 21.07 у відпустці", а
    базова колонка табеля починається щойно з 31.07) - НЕ друкарська помилка
    (дата цілком правильна, просто раніша за відстежуваний діапазон), і сам
    СТАТУС події ЗБІГАЄТЬСЯ з тим, що ВЖЕ стоїть у базовій колонці ("РВЗ" у
    base_workbook для ПЕРШОГО) - подія лише ПІДТВЕРДЖУЄ вже наявний запис,
    базова колонка НІКОЛИ не змінюється, тож подія просто НЕМА КУДИ
    застосовувати - мовчки пропускається, БЕЗ запису на ручну перевірку."""
    sheet = ot.Timesheet(base_workbook, "Табель")
    events = [{"pib_raw": "ПЕРШИЙ Перший Перший", "status": "РВЗ", "effective_date": date(2026, 7, 2)}]

    unresolved = ot.apply_events(sheet, events, report_dates=[date(2026, 8, 1)])

    assert unresolved == []


def test_apply_events_reports_date_before_the_earliest_column_when_it_contradicts_the_baseline(base_workbook):
    """На відміну від тесту вище - дата РАНІШЕ найпершої колонки САМА ПО СОБІ
    ще НЕ доказ, що це не друкарська помилка: якщо статус події НЕ збігається
    з тим, що вже стоїть у базовій колонці ("РВЗ" у base_workbook, подія тут
    - "ВП"), сумнів не знято - лишається на ручну перевірку, як і раніше."""
    sheet = ot.Timesheet(base_workbook, "Табель")
    events = [{"pib_raw": "ПЕРШИЙ Перший Перший", "status": "ВП", "effective_date": date(2026, 7, 2)}]

    unresolved = ot.apply_events(sheet, events, report_dates=[date(2026, 8, 1)])

    assert len(unresolved) == 1
    assert "відсутня серед колонок" in unresolved[0]["reason"]


def test_apply_events_reports_out_of_range_date_within_the_tracked_period(base_workbook):
    """На відміну від дати РАНІШЕ найпершої колонки (мовчки пропускається,
    тест вище) - дата, якої немає серед колонок з ІНШОЇ причини (тут - вона
    ПІЗНІША за останню колонку табеля, типова причина - друкарська помилка
    в самому рапорті) - і далі лишається на ручну перевірку, як раніше."""
    sheet = ot.Timesheet(base_workbook, "Табель")
    events = [{"pib_raw": "ПЕРШИЙ Перший Перший", "status": "ВП", "effective_date": date(2026, 8, 10)}]

    unresolved = ot.apply_events(sheet, events, report_dates=[date(2026, 8, 1)])

    assert len(unresolved) == 1
    assert "відсутня серед колонок" in unresolved[0]["reason"]


def test_apply_events_silently_skips_date_exactly_one_day_after_the_latest_column(base_workbook):
    """Реальний випадок, підтверджений користувачем: рапорт ОСТАННЬОГО дня
    місяця описує складену подію ("виписаний ... та проходить ВЛК ...,
    потребує відпустки ..." - content/daily_report_reader.
    _discharge_vlk_leave_events), де відпустка (друга подія) обчислюється
    як "наступний день" - РІВНО день ПІСЛЯ останньої наявної колонки-дати
    (тут - 03.08.2026, тож "наступний день" - 04.08.2026, якого табель ще
    не охоплює). НЕ друкарська помилка (сам НАСТУПНИЙ місяць просто ще не
    існує як колонки цього табеля) - мовчки пропускається, БЕЗ запису на
    ручну перевірку, на відміну від дати, що ПРОСТО пізніша за останню
    колонку з ІНШОЇ причини (тест вище, "2026-08-10" - на 7 днів пізніше,
    а не рівно на 1)."""
    sheet = ot.Timesheet(base_workbook, "Табель")
    events = [{"pib_raw": "ПЕРШИЙ Перший Перший", "status": "ВПСЗ", "effective_date": date(2026, 8, 4)}]

    unresolved = ot.apply_events(sheet, events, report_dates=[date(2026, 8, 3)])

    assert unresolved == []


def test_apply_events_warns_on_conflicting_same_day_statuses(base_workbook):
    """"ВП" і "Розп" - НАВМИСНО пара, де жоден автоматичний механізм (ні
    STATUS_CONFLICT_OVERRIDES, ні _automatic_conflict_winner - ЖОДЕН із
    двох не оплачується за замовчуванням і ЖОДЕН не в STATUS_CONFLICT_
    PRIORITY_EXEMPT) не дає відповіді - демонструє запасний шлях "дійсно
    невідомо, лишається на ручну перевірку"."""
    sheet = ot.Timesheet(base_workbook, "Табель")
    events = [
        {"pib_raw": "ПЕРШИЙ Перший Перший", "status": "ВП", "effective_date": date(2026, 8, 1)},
        {"pib_raw": "ПЕРШИЙ Перший Перший", "status": "Розп", "effective_date": date(2026, 8, 1)},
    ]

    unresolved = ot.apply_events(sheet, events, report_dates=[date(2026, 8, 1)])

    assert len(unresolved) == 1
    assert "суперечливі статуси" in unresolved[0]["reason"]
    assert sheet.ws.cell(row=2, column=5).value == "Розп"  # немає переможця для цієї пари - останній перемагає


def test_apply_events_resolves_vp_vpsz_conflict_without_manual_review(base_workbook):
    """Реальний випадок: "ВП" і "ВПСЗ" для однієї людини/дати не є справжньою
    суперечністю (ВПСЗ - той самий факт відпустки, лише уточнена причина) -
    ВПСЗ має застосуватись напряму, без запису на ручну перевірку, незалежно
    від порядку появи в рапорті."""
    sheet = ot.Timesheet(base_workbook, "Табель")
    events = [
        {"pib_raw": "ПЕРШИЙ Перший Перший", "status": "ВП", "effective_date": date(2026, 8, 1)},
        {"pib_raw": "ПЕРШИЙ Перший Перший", "status": "ВПСЗ", "effective_date": date(2026, 8, 1)},
    ]

    unresolved = ot.apply_events(sheet, events, report_dates=[date(2026, 8, 1)])

    assert unresolved == []
    assert sheet.ws.cell(row=2, column=5).value == "ВПСЗ"


def test_apply_events_resolves_vpsz_vp_conflict_regardless_of_order(base_workbook):
    sheet = ot.Timesheet(base_workbook, "Табель")
    events = [
        {"pib_raw": "ПЕРШИЙ Перший Перший", "status": "ВПСЗ", "effective_date": date(2026, 8, 1)},
        {"pib_raw": "ПЕРШИЙ Перший Перший", "status": "ВП", "effective_date": date(2026, 8, 1)},
    ]

    unresolved = ot.apply_events(sheet, events, report_dates=[date(2026, 8, 1)])

    assert unresolved == []
    assert sheet.ws.cell(row=2, column=5).value == "ВПСЗ"


def test_apply_events_treats_vpsz_ppd_as_a_genuine_conflict(base_workbook):
    """Рішення користувача: "ВПСЗ" (прогноз відпустки з
    "потребує відпустки ...") і "ППД" (фактичне прибуття на постійний пункт
    дислокації) для однієї людини/дати - НЕ зареєстрована в
    STATUS_CONFLICT_OVERRIDES пара (на відміну від "ВП"/"ВПСЗ") - справжня
    суперечність, лишається на ручну перевірку, останній перемагає."""
    sheet = ot.Timesheet(base_workbook, "Табель")
    events = [
        {"pib_raw": "ПЕРШИЙ Перший Перший", "status": "ВПСЗ", "effective_date": date(2026, 8, 1)},
        {"pib_raw": "ПЕРШИЙ Перший Перший", "status": "ППД", "effective_date": date(2026, 8, 1)},
    ]

    unresolved = ot.apply_events(sheet, events, report_dates=[date(2026, 8, 1)])

    assert len(unresolved) == 1
    assert "суперечливі статуси" in unresolved[0]["reason"]
    assert sheet.ws.cell(row=2, column=5).value == "ППД"


@pytest.mark.parametrize("order", [("ППД", "СЗЧ"), ("СЗЧ", "ППД")])
def test_apply_events_resolves_ppd_szch_conflict_as_szch(base_workbook, order):
    """Рішення користувача 14.12.2026 (реальний випадок): рапорт 12.12 -
    людина прибула до ППД 12.12, рапорт 13.12 - у таблиці "СЗЧ:" з тією самою
    датою. Застосовується СЗЧ, без ручної перевірки й незалежно від порядку."""
    sheet = ot.Timesheet(base_workbook, "Табель")
    events = [
        {"pib_raw": "ПЕРШИЙ Перший Перший", "status": status, "effective_date": date(2026, 8, 1),
         "report_date": report_date}
        for status, report_date in zip(order, (date(2026, 8, 1), date(2026, 8, 2)))
    ]

    unresolved = ot.apply_events(sheet, events, report_dates=[date(2026, 8, 1), date(2026, 8, 2)])

    assert unresolved == []
    assert sheet.ws.cell(row=2, column=5).value == "СЗЧ"


@pytest.mark.parametrize("report_dates, where", [
    ((date(2026, 8, 2), date(2026, 8, 3)), 'в рапортах - "ВП" (рапорт 02.08.2026) і "Розп" (рапорт 03.08.2026)'),
    ((date(2026, 8, 1), date(2026, 8, 1)), 'в рапорті 01.08.2026 - "ВП" і "Розп"'),
    ((None, None), 'в рапорті - "ВП" і "Розп"'),
], ids=["two-reports", "one-report", "unknown-report"])
def test_conflict_names_the_reports_and_the_applied_status(base_workbook, report_dates, where):
    """Реальний випадок: "суперечливі статуси в рапорті - "ППД" і "СЗЧ"
    (застосовано останній)" - статуси були з двох рапортів, і не видно, який
    із них застосовано."""
    sheet = ot.Timesheet(base_workbook, "Табель")
    events = [
        {"pib_raw": "ПЕРШИЙ Перший Перший", "status": status, "effective_date": date(2026, 8, 1),
         **({"report_date": report_date} if report_date else {})}
        for status, report_date in zip(("ВП", "Розп"), report_dates)
    ]

    (record,) = ot.apply_events(sheet, events, report_dates=[date(2026, 8, 1), date(2026, 8, 2), date(2026, 8, 3)])

    assert record["reason"] == (
        f'"ПЕРШИЙ Перший Перший" 01.08.2026: суперечливі статуси {where}, застосовано "Розп" (останній).'
    )


def _two_reports(first, later):
    """Події однієї людини на 01.08: (статус, дата рапорту) з двох рапортів."""
    return [{"pib_raw": "ПЕРШИЙ Перший Перший", "status": status, "effective_date": date(2026, 8, 1),
             "report_date": report_date} for status, report_date in (first, later)]


def test_later_report_of_a_change_after_the_earlier_report_wins_without_review(base_workbook):
    """Реальний випадок 19.12.2026: рапорт за день - людина прибула з
    відрядження (РВЗ, удень), рапорт наступного дня - вибула у відпустку
    тим самим днем (ВП, увечері, вже після попереднього рапорту). На день -
    ВП, без ручної перевірки."""
    sheet = ot.Timesheet(base_workbook, "Табель")
    events = _two_reports(("РВЗ", date(2026, 8, 1)), ("ВП", date(2026, 8, 2)))

    unresolved = ot.apply_events(sheet, events, report_dates=[date(2026, 8, 1), date(2026, 8, 2)])

    assert unresolved == []
    assert [sheet.ws.cell(row=2, column=col).value for col in (5, 6)] == ["ВП", "ВП"]


@pytest.mark.parametrize("first, later", [
    (("РВЗ", date(2026, 8, 2)), ("ВП", date(2026, 8, 3))),  # обидва рапорти - вже після дня
    (("РВЗ", date(2026, 8, 1)), ("ВП", date(2026, 8, 1))),  # той самий рапорт
], ids=["both-reports-later", "same-report"])
def test_other_conflicts_of_two_statuses_still_go_to_review(base_workbook, first, later):
    sheet = ot.Timesheet(base_workbook, "Табель")

    unresolved = ot.apply_events(sheet, _two_reports(first, later),
                                 report_dates=[date(2026, 8, 1), date(2026, 8, 2), date(2026, 8, 3)])

    assert len(unresolved) == 1 and "суперечливі статуси" in unresolved[0]["reason"]


def _same_report(*items):
    """Події ПЕРШОГО на 01.08 з одного рапорту 01.08: (статус, підзаголовок таблиці)."""
    return [{"pib_raw": "ПЕРШИЙ Перший Перший", "status": status, "effective_date": date(2026, 8, 1),
             "heading": heading, "report_date": date(2026, 8, 1)} for status, heading in items]


@pytest.mark.parametrize("order", [1, -1], ids=["departure-first", "arrival-first"])
def test_departure_and_return_from_it_in_one_report_mean_the_return(base_workbook, order):
    """Рішення користувача 24.12.2026 (реальний рапорт 23.12.2026): у
    ВИБУЛИ "У відпустку:" (ВПС) і в ПРИБУЛИ "З відпустки:" (РВЗ) з тією
    самою датою - людина вибула й того ж дня повернулась: РВЗ, без ручної
    перевірки, хоч би в якому порядку таблиці. Прибуття з іншого ("З
    відрядження:") - що було раніше, не відомо: ручна перевірка, як і була."""
    sheet = ot.Timesheet(base_workbook, "Табель")
    events = _same_report(("ВПС", "У відпустку:"), ("РВЗ", "З відпустки:"))[::order]

    assert ot.apply_events(sheet, events, report_dates=[date(2026, 8, 1)]) == []
    assert sheet.ws.cell(row=2, column=5).value == "РВЗ"

    other = _same_report(("ВПС", "У відпустку:"), ("РВЗ", "З відрядження:"))[::order]
    unresolved = ot.apply_events(ot.Timesheet(base_workbook, "Табель"), other, report_dates=[date(2026, 8, 1)])
    assert len(unresolved) == 1 and "суперечливі статуси" in unresolved[0]["reason"]


_LEAVES = ["ВП", "ВПС", "ВПСЗ", "ВПБП"]


def _statuses_after_events(tmp_path, *statuses, manual=None):
    """Статуси ПЕРШОГО за 01.08... після apply_events: перший - базовий стан, далі
    подія кожного дня (None - подій немає). manual - {номер дня: вписаний вручну}."""
    manual = manual or {}
    days = len(statuses)
    sheet = _wide_timesheet(tmp_path, "ПЕРШИЙ Перший Перший", [statuses[0]] + [manual.get(day) for day in range(2, days + 1)], days=days)
    events = [
        {"pib_raw": "ПЕРШИЙ Перший Перший", "status": status, "effective_date": date(2026, 8, day)}
        for day, status in enumerate(statuses, start=1) if status and day > 1
    ]
    ot.apply_events(sheet, events, report_dates=[date(2026, 8, day) for day in range(1, days + 1)])
    return [sheet.ws.cell(row=2, column=col).value for col, _day in sheet.date_columns]


@pytest.mark.parametrize("leave", _LEAVES)
def test_vlk_between_days_of_a_leave_stays_the_leave(tmp_path, leave):
    """Рішення користувача: ВЛК під час відпустки не оплачується, періоди йдуть
    паралельно, і відпустка будь-якого типу важливіша: ВП - ВЛК - ВП це ВП."""
    assert _statuses_after_events(tmp_path, leave, "ВЛК", leave) == [leave, leave, leave]


def test_several_vlk_days_between_days_of_a_leave_stay_the_leave(tmp_path):
    assert _statuses_after_events(tmp_path, "ВПСЗ", "ВЛК", None, None, "ВПСЗ") == ["ВПСЗ"] * 5


def test_vlk_between_two_different_leaves_continues_the_first_one(tmp_path):
    assert _statuses_after_events(tmp_path, "ВПСЗ", "ВЛК", "ВП") == ["ВПСЗ", "ВПСЗ", "ВП"]


def test_vlk_day_inside_a_leave_gets_the_color_of_the_leave(tmp_path):
    sheet = _wide_timesheet(tmp_path, "ПЕРШИЙ Перший Перший", ["ВПСЗ", None, None], days=3)
    events = [
        {"pib_raw": "ПЕРШИЙ Перший Перший", "status": "ВЛК", "effective_date": date(2026, 8, 2)},
        {"pib_raw": "ПЕРШИЙ Перший Перший", "status": "ВПСЗ", "effective_date": date(2026, 8, 3), "is_forecast": True},
    ]

    ot.apply_events(sheet, events, report_dates=[date(2026, 8, day) for day in (1, 2, 3)])

    cell = sheet.ws.cell(row=2, column=5)
    assert cell.value == "ВПСЗ"
    assert cell.fill.start_color.rgb == STATUS_COLORS["ВПСЗ"]


@pytest.mark.parametrize("statuses", [
    ("РВЗ", "ВЛК", "ВПСЗ"),  # відпустка лише після ВЛК
    ("ВПСЗ", "ВЛК", "РВЗ"),  # відпустка лише перед ВЛК
    ("ВПСЗ", "ВЛК"),  # що далі, ще невідомо
    ("ШП", "ВЛК", "ШП"),
    ("ВПСЗ", "ВЛК", "РВЗ", "ВПСЗ", "ВПСЗ"),
    ("ВЛК", "ВПСЗ"),  # базова колонка не змінюється
])
def test_vlk_stays_when_it_is_not_between_days_of_a_leave(tmp_path, statuses):
    assert _statuses_after_events(tmp_path, *statuses) == list(statuses)


def test_other_status_between_days_of_a_leave_stays(tmp_path):
    """Правило лише про ВЛК: лікування посеред відпустки лишається лікуванням."""
    assert _statuses_after_events(tmp_path, "ВПСЗ", "ШП", "ВПСЗ") == ["ВПСЗ", "ШП", "ВПСЗ"]


def test_vlk_written_by_hand_between_days_of_a_leave_stays(tmp_path):
    """Вписане вручну в resources/ОБЛІК.xlsx важливіше за правила (рішення користувача)."""
    assert _statuses_after_events(tmp_path, "ВПСЗ", None, "ВПСЗ", manual={2: "ВЛК"}) == ["ВПСЗ", "ВЛК", "ВПСЗ"]


@pytest.mark.parametrize("leave", _LEAVES)
@pytest.mark.parametrize("first_is_vlk", [True, False])
def test_leave_wins_a_same_day_conflict_with_vlk(tmp_path, leave, first_is_vlk):
    """Рішення користувача: ВЛК під час відпустки не оплачується, тож правило "хто
    оплачується" тут більше не діє."""
    sheet = _wide_timesheet(tmp_path, "ПЕРШИЙ Перший Перший", ["РВЗ", None], days=2)
    statuses = ["ВЛК", leave] if first_is_vlk else [leave, "ВЛК"]
    events = [{"pib_raw": "ПЕРШИЙ Перший Перший", "status": status, "effective_date": date(2026, 8, 2)} for status in statuses]

    unresolved = ot.apply_events(sheet, events, report_dates=[date(2026, 8, 1), date(2026, 8, 2)])

    assert unresolved == []
    assert sheet.ws.cell(row=2, column=5).value == leave


def test_automatic_conflict_winner_prefers_the_paid_status_over_unpaid():
    """За ШП належить виплата, а ВПСЗ сама по собі не оплачується, тож ШП
    автоматично перемагає, незалежно від порядку аргументів. ВЛК проти відпустки
    сюди не доходить: цю пару вирішує STATUS_CONFLICT_OVERRIDES."""
    assert ot._automatic_conflict_winner("ВПСЗ", "ШП") == "ШП"
    assert ot._automatic_conflict_winner("ШП", "ВПСЗ") == "ШП"


def test_automatic_conflict_winner_returns_none_when_both_statuses_are_paid():
    """"ШП" і "ВЛК" - ОБИДВА оплачуються за замовчуванням - автоматичне
    правило НЕ має сенсу тут (яка саме причина відсутності правильна -
    питання до людини, не до платіжної категорії)."""
    assert ot._automatic_conflict_winner("ШП", "ВЛК") is None


def test_automatic_conflict_winner_returns_none_when_neither_status_is_paid():
    """"ВП" і "ВПСЗ" НЕ в STATUS_CONFLICT_PAID_BY_DEFAULT (ця пара й так уже
    має власний запис у STATUS_CONFLICT_OVERRIDES, перевірений РАНІШЕ - тут
    перевіряється САМА функція, напряму, без цього раннього запису)."""
    assert ot._automatic_conflict_winner("ВП", "ВПСЗ") is None


def test_automatic_conflict_winner_returns_none_when_either_status_is_exempt():
    """"СЗЧ" - у STATUS_CONFLICT_PRIORITY_EXEMPT - автоматичне правило
    НІКОЛИ не застосовується, коли він бере участь у суперечності, навіть
    проти статусу, що оплачується ("ВЛК") - адміністративний/дисциплінарний
    статус, а не "хто більше заробляє"."""
    assert ot._automatic_conflict_winner("СЗЧ", "ВЛК") is None
    assert ot._automatic_conflict_winner("ВЛК", "СЗЧ") is None


def test_apply_events_resolves_vpsz_shp_conflict_via_automatic_payment_priority(base_workbook):
    """Наскрізний (apply_events) випадок: "ШП" автоматично перемагає "ВПСЗ"
    (STATUS_CONFLICT_PAID_BY_DEFAULT) без запису на ручну перевірку: цієї пари
    немає в статичному STATUS_CONFLICT_OVERRIDES."""
    sheet = ot.Timesheet(base_workbook, "Табель")
    events = [
        {"pib_raw": "ПЕРШИЙ Перший Перший", "status": "ВПСЗ", "effective_date": date(2026, 8, 1)},
        {"pib_raw": "ПЕРШИЙ Перший Перший", "status": "ШП", "effective_date": date(2026, 8, 1)},
    ]

    unresolved = ot.apply_events(sheet, events, report_dates=[date(2026, 8, 1)])

    assert unresolved == []
    assert sheet.ws.cell(row=2, column=5).value == "ШП"


def test_apply_events_automatic_priority_never_overrides_an_exempt_status(base_workbook):
    """Реальний випадок, підтверджений користувачем: "СЗЧ" (у STATUS_
    CONFLICT_PRIORITY_EXEMPT) НЕ повинен поступатись статусу, що оплачується
    ("ВЛК"), лише тому, що той оплачується - лишається СПРАВЖНЬОЮ
    суперечністю на ручну перевірку, так само як до цієї можливості."""
    sheet = ot.Timesheet(base_workbook, "Табель")
    events = [
        {"pib_raw": "ПЕРШИЙ Перший Перший", "status": "СЗЧ", "effective_date": date(2026, 8, 1)},
        {"pib_raw": "ПЕРШИЙ Перший Перший", "status": "ВЛК", "effective_date": date(2026, 8, 1)},
    ]

    unresolved = ot.apply_events(sheet, events, report_dates=[date(2026, 8, 1)])

    assert len(unresolved) == 1
    assert "суперечливі статуси" in unresolved[0]["reason"]
    assert sheet.ws.cell(row=2, column=5).value == "ВЛК"  # немає переможця - останній перемагає, як і раніше


def test_apply_events_manual_conflict_table_still_wins_over_automatic_priority(base_workbook):
    """КРИТИЧНИЙ регресійний тест - "не поламавши логіку", за прямою
    вимогою користувача: {РВЗ,ВЛК}->РВЗ (STATUS_CONFLICT_OVERRIDES) - давно
    підтверджений виняток (комісія не забрала весь день, людина того самого
    дня повернулась) - "ВЛК" оплачується, а РВЗ (DEFAULT_STATUS) - ні, тож
    САМА ПО СОБІ автоматична формула дала б ПРОТИЛЕЖНУ, неправильну
    відповідь ("ВЛК"). Статична таблиця МАЄ перевірятись і перемагати
    ПЕРШОЮ - цей реальний випадок не повинен зламатись."""
    sheet = ot.Timesheet(base_workbook, "Табель")
    events = [
        {"pib_raw": "ПЕРШИЙ Перший Перший", "status": "ВЛК", "effective_date": date(2026, 8, 1)},
        {"pib_raw": "ПЕРШИЙ Перший Перший", "status": DEFAULT_STATUS, "effective_date": date(2026, 8, 1)},
    ]

    unresolved = ot.apply_events(sheet, events, report_dates=[date(2026, 8, 1)])

    assert unresolved == []
    assert sheet.ws.cell(row=2, column=5).value == DEFAULT_STATUS


def test_apply_events_leave_for_treatment_after_wound_treatment_is_vpbp(tmp_path):
    """Рішення користувача 18.12.2026: відпустка для лікування з тексту
    рапорту ("medical_leave" чи "ВПСЗ"), коли напередодні людина на БПШП, -
    "ВПБП"; без БПШП - як у події; звичайна відпустка ("ВП" без
    "medical_leave") - як у події."""
    path = _write_workbook(tmp_path / "ОБЛІК.xlsx", _HEADER, [
        ["Посада1", "сержант", "ПЕРШИЙ Перший Перший", "БПШП", None, None, None, ""],
        ["Посада2", "матрос", "ДРУГИЙ Другий Другий", "РВЗ", None, None, None, ""],
        ["Посада3", "матрос", "ТРЕТІЙ Третій Третій", "БПШП", None, None, None, ""],
    ])
    sheet = ot.Timesheet(path, "Табель")
    events = [
        {"pib_raw": "ПЕРШИЙ Перший Перший", "status": "ВПСЗ", "effective_date": date(2026, 8, 2),
         "is_forecast": True, "medical_leave": True},
        {"pib_raw": "ДРУГИЙ Другий Другий", "status": "ВПСЗ", "effective_date": date(2026, 8, 2), "medical_leave": True},
        {"pib_raw": "ТРЕТІЙ Третій Третій", "status": "ВП", "effective_date": date(2026, 8, 2)},
    ]

    assert ot.apply_events(sheet, events, report_dates=[date(2026, 8, 3)]) == []

    def row(number):
        return [sheet.ws.cell(row=number, column=column).value for column in range(5, 8)]

    assert row(2) == ["БПШП", "ВПБП", "ВПБП"]
    assert row(3) == ["РВЗ", "ВПСЗ", "ВПСЗ"]
    assert row(4) == ["БПШП", "ВП", "ВП"]


def test_apply_events_a_real_fact_always_beats_a_forecast_regardless_of_order(base_workbook):
    """Реальний випадок, підтверджений користувачем: рапорт передбачає
    відпустку "наступного дня" після ВЛК (is_forecast=True - сама дата
    відпустки НЕ прочитана з тексту, лише ОБЧИСЛЕНА), а ПІЗНІШИЙ рапорт
    фактично повідомляє, що людина того самого дня повернулась на ППД, а
    відпустка почалась лише кількома днями пізніше - справжній ФАКТ (без
    is_forecast) МАЄ перемогти прогноз, БЕЗ запису на ручну перевірку,
    незалежно від того, який із двох прийшов першим."""
    sheet = ot.Timesheet(base_workbook, "Табель")
    forecast = {"pib_raw": "ПЕРШИЙ Перший Перший", "status": "ВПСЗ", "effective_date": date(2026, 8, 1), "is_forecast": True}
    fact = {"pib_raw": "ПЕРШИЙ Перший Перший", "status": "ППД", "effective_date": date(2026, 8, 1)}

    unresolved = ot.apply_events(sheet, [forecast, fact], report_dates=[date(2026, 8, 1)])

    assert unresolved == []
    assert sheet.ws.cell(row=2, column=5).value == "ППД"

    sheet = ot.Timesheet(base_workbook, "Табель")
    unresolved = ot.apply_events(sheet, [fact, forecast], report_dates=[date(2026, 8, 1)])

    assert unresolved == []
    assert sheet.ws.cell(row=2, column=5).value == "ППД"


def test_apply_events_resolves_same_day_vlk_round_trip_to_default_status(base_workbook):
    """Реальний випадок, підтверджений користувачем: ОДИН рапорт містить і
    "Вибув ... до [ВЛК]" (заголовок "На проходженн...", статус "ВЛК"), і
    "Прибув ... з [ВЛК]" (заголовок "З проходженн...", DEFAULT_STATUS) - З
    ТІЄЮ САМОЮ датою - людина вибула на комісію й ОДРАЗУ Ж того самого дня
    повернулась - увесь день МАЄ рахуватись звичайним "у районі виконання
    завдань" (DEFAULT_STATUS), а не "ВЛК", незалежно від порядку появи в
    рапорті, без запису на ручну перевірку."""
    sheet = ot.Timesheet(base_workbook, "Табель")
    events = [
        {"pib_raw": "ПЕРШИЙ Перший Перший", "status": "ВЛК", "effective_date": date(2026, 8, 1)},
        {"pib_raw": "ПЕРШИЙ Перший Перший", "status": DEFAULT_STATUS, "effective_date": date(2026, 8, 1)},
    ]

    unresolved = ot.apply_events(sheet, events, report_dates=[date(2026, 8, 1)])

    assert unresolved == []
    assert sheet.ws.cell(row=2, column=5).value == DEFAULT_STATUS

    sheet = ot.Timesheet(base_workbook, "Табель")
    unresolved = ot.apply_events(sheet, list(reversed(events)), report_dates=[date(2026, 8, 1)])

    assert unresolved == []
    assert sheet.ws.cell(row=2, column=5).value == DEFAULT_STATUS


def test_apply_events_resolves_same_day_vlk_completion_and_ppd_arrival_to_ppd(base_workbook):
    """Реальний випадок, підтверджений користувачем: рапорт одного дня -
    "ДАТА закінчив проходження ВЛК" (ВЛК), рапорт наступного дня - таблиця
    "З проходження ВЛК:" з "Прибув до пункту постійної дислокації" (ППД) з
    ТІЄЮ САМОЮ датою - день і подальші дні МАЮТЬ бути "ППД" (той самий
    принцип, що й {РВЗ,ВЛК}->РВЗ), незалежно від порядку, без ручної
    перевірки - а не "ВЛК" за правилом "хто оплачується"."""
    events = [
        {"pib_raw": "ПЕРШИЙ Перший Перший", "status": "ВЛК", "effective_date": date(2026, 8, 1)},
        {"pib_raw": "ПЕРШИЙ Перший Перший", "status": "ППД", "effective_date": date(2026, 8, 1)},
    ]
    for ordered in (events, list(reversed(events))):
        sheet = ot.Timesheet(base_workbook, "Табель")
        unresolved = ot.apply_events(sheet, ordered, report_dates=[date(2026, 8, 1), date(2026, 8, 2)])

        assert unresolved == []
        assert sheet.ws.cell(row=2, column=5).value == "ППД"
        assert sheet.ws.cell(row=2, column=6).value == "ППД"


def test_apply_events_applies_an_overridden_after_hours_event_from_the_next_day(base_workbook):
    """Реальний випадок, підтверджений користувачем: на 01.08 вручну "ППД",
    рапорт - "прибув в район виконання завдань 01.08 після 17:00" (РВЗ) -
    01.08 лишається вручну вписаним "ППД", з 02.08 - РВЗ. Без "після 17:00"
    вручну вписаний статус, як і раніше, продовжується далі; вручну вписаний
    статус і на наступний день теж перемагає."""
    def run(after_hours, manual_next_day=None):
        sheet = ot.Timesheet(base_workbook, "Табель")
        sheet.ws.cell(row=2, column=4, value="ВЛК")
        sheet.ws.cell(row=2, column=5, value="ППД")
        sheet.ws.cell(row=2, column=6, value=manual_next_day)
        event = {"pib_raw": "ПЕРШИЙ Перший Перший", "status": DEFAULT_STATUS, "effective_date": date(2026, 8, 1)}
        if after_hours:
            event["after_hours"] = True
        unresolved = ot.apply_events(sheet, [event], report_dates=[date(2026, 8, 1), date(2026, 8, 2), date(2026, 8, 3)])
        assert unresolved == []
        return [sheet.ws.cell(row=2, column=c).value for c in (5, 6, 7)]

    assert run(after_hours=True) == ["ППД", DEFAULT_STATUS, DEFAULT_STATUS]
    assert run(after_hours=False) == ["ППД", "ППД", "ППД"]
    assert run(after_hours=True, manual_next_day="ППД") == ["ППД", "ППД", "ППД"]


_EVENING_ARRIVAL = {
    "pib_raw": "ПЕРШИЙ Перший Перший", "status": DEFAULT_STATUS, "effective_date": date(2026, 8, 1), "after_hours": True,
}
_ARRIVAL_WEEK = [date(2026, 8, 1), date(2026, 8, 2), date(2026, 8, 3)]


def _days_after_arrival(sheet):
    return [sheet.ws.cell(row=2, column=col).value for col in (5, 6, 7)]


@pytest.mark.parametrize("previous_status", ["ВЛК", "ВД", "Навч", "ППД", "ШП"])
def test_apply_events_evening_arrival_is_ppd_that_day_and_duty_from_the_next(base_workbook, previous_status):
    """Рапорт складається станом на 17 годину, тож хто прибув у район
    виконання завдань "після 17.00", того дня ще не там: день - ППД, РВЗ - з
    наступного дня (рішення користувача). Звідки людина прибула, не важить."""
    sheet = ot.Timesheet(base_workbook, "Табель")
    sheet.ws.cell(row=2, column=4, value=previous_status)

    assert ot.apply_events(sheet, [_EVENING_ARRIVAL], _ARRIVAL_WEEK) == []

    assert _days_after_arrival(sheet) == [AFTER_HOURS_ARRIVAL_STATUS, DEFAULT_STATUS, DEFAULT_STATUS]
    assert sheet.after_hours_arrivals == {(2, date(2026, 8, 1))}


def test_apply_events_same_evening_arrival_gives_the_same_days_with_or_without_a_manual_cell(base_workbook):
    """Реальний випадок: двоє людей з однаковим записом рапорту ("дата після
    17.00, прибув з ВЛК"). Одному ППД вписали вручну, і він мав ППД, РВЗ, а
    другий без вписаного ППД одразу отримав РВЗ."""
    def days(manual):
        sheet = ot.Timesheet(base_workbook, "Табель")
        sheet.ws.cell(row=2, column=4, value="ВЛК")
        sheet.ws.cell(row=2, column=5, value=manual)
        ot.apply_events(sheet, [_EVENING_ARRIVAL], _ARRIVAL_WEEK)
        return _days_after_arrival(sheet), sheet.after_hours_arrivals

    assert days(manual=AFTER_HOURS_ARRIVAL_STATUS) == days(manual=None)


def test_apply_events_other_manual_status_on_an_evening_arrival_day_still_wins(base_workbook):
    """Вписане вручну важливіше за рапорт, і таким днем людина керує сама: ППД
    тут немає, тож і позначки для звірки з книгами немає."""
    sheet = ot.Timesheet(base_workbook, "Табель")
    sheet.ws.cell(row=2, column=5, value="ВЛК")

    ot.apply_events(sheet, [_EVENING_ARRIVAL], _ARRIVAL_WEEK)

    assert _days_after_arrival(sheet) == ["ВЛК", DEFAULT_STATUS, DEFAULT_STATUS]
    assert sheet.after_hours_arrivals == set()


def test_apply_events_event_of_the_next_day_beats_the_evening_arrival(base_workbook):
    sheet = ot.Timesheet(base_workbook, "Табель")
    next_day = {"pib_raw": "ПЕРШИЙ Перший Перший", "status": "ШП", "effective_date": date(2026, 8, 2)}

    ot.apply_events(sheet, [_EVENING_ARRIVAL, next_day], _ARRIVAL_WEEK)

    assert _days_after_arrival(sheet) == [AFTER_HOURS_ARRIVAL_STATUS, "ШП", "ШП"]


def test_apply_events_arrival_without_a_time_is_duty_at_once(base_workbook):
    sheet = ot.Timesheet(base_workbook, "Табель")
    arrival = {key: value for key, value in _EVENING_ARRIVAL.items() if key != "after_hours"}

    ot.apply_events(sheet, [arrival], _ARRIVAL_WEEK)

    assert _days_after_arrival(sheet) == [DEFAULT_STATUS, DEFAULT_STATUS, DEFAULT_STATUS]
    assert sheet.after_hours_arrivals == set()


def test_apply_events_departure_after_hours_stays_on_its_own_date(base_workbook):
    """Реальні випадки: "вибув до лікарні 20.10 після 17.00", і підрозділ теж
    подає БПШП із 20.10. Правило лише про прибуття в район виконання завдань."""
    sheet = ot.Timesheet(base_workbook, "Табель")

    ot.apply_events(sheet, [{**_EVENING_ARRIVAL, "status": "ШП"}], _ARRIVAL_WEEK)

    assert _days_after_arrival(sheet) == ["ШП", "ШП", "ШП"]
    assert sheet.after_hours_arrivals == set()


def test_apply_events_evening_arrival_on_the_last_report_day_leaves_the_next_day_empty(base_workbook):
    """Дата після останнього рапорту не заповнюється: РВЗ на неї покаже наступний рапорт."""
    sheet = ot.Timesheet(base_workbook, "Табель")

    ot.apply_events(sheet, [_EVENING_ARRIVAL], [date(2026, 8, 1)])

    assert _days_after_arrival(sheet) == [AFTER_HOURS_ARRIVAL_STATUS, None, None]


def test_apply_payment_values_replaces_default_status_with_the_numeric_value(base_workbook):
    sheet = ot.Timesheet(base_workbook, "Табель")
    sheet.ws.cell(row=2, column=4, value="ВП")  # ПЕРШИЙ 31.07 - нейтралізовано, поза увагою цього тесту
    sheet.ws.cell(row=2, column=5, value="РВЗ")  # ПЕРШИЙ, 01.08
    payment_values = {(ot.normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 8, 1)): [100]}

    unresolved = ot.apply_payment_values(sheet, payment_values)

    assert unresolved == []
    assert sheet.ws.cell(row=2, column=5).value == 100


def test_apply_payment_values_remembers_the_status_behind_a_number(tmp_path):
    """Число - лише вид оплати, тож статус, який воно замінило, лишається в
    Timesheet.statuses_behind_numbers: ППД (фіксоване перетворення) і БЗВП
    (подав підрозділ). Категорія поверх "РВЗ" і текстове "100_БПШП" - ні."""
    header = ["ПОСАДА", "ЗВАННЯ", "ПІБ"] + [datetime(2026, 8, day) for day in range(1, 5)]
    path = _write_workbook(tmp_path / "ОБЛІК.xlsx", header, [
        ["Посада1", "сержант", "ПЕРШИЙ Перший Перший", "ППД", "РВЗ", "РВЗ", "БПШП"],
    ])
    sheet = ot.Timesheet(path, "Табель")
    key = ot.normalize_name("ПЕРШИЙ Перший Перший")

    ot.apply_payment_values(sheet, {(key, date(2026, 8, 2)): ["БЗВП"], (key, date(2026, 8, 3)): [100]})

    assert [sheet.ws.cell(row=2, column=col).value for col in range(4, 8)] == [10, 10, 100, "100_БПШП"]
    assert sheet.statuses_behind_numbers == {(2, date(2026, 8, 1)): "ППД", (2, date(2026, 8, 2)): "БЗВП"}


def test_apply_payment_values_remembers_the_status_behind_a_category(tmp_path):
    """Текст-категорія теж лише вид оплати: 10_МЕД - це і ШП, і ЛМР, і ВЛК, а
    звірці з журналом лікування треба знати, що саме. Звіти показують
    категорію, тож це окремий словник."""
    header = ["ПОСАДА", "ЗВАННЯ", "ПІБ"] + [datetime(2026, 8, day) for day in range(1, 6)]
    path = _write_workbook(tmp_path / "ОБЛІК.xlsx", header, [
        ["Посада1", "сержант", "ПЕРШИЙ Перший Перший", "ШП", "ШП", "ВЛК", "РВЗ", "БПШП"],
    ])
    sheet = ot.Timesheet(path, "Табель")
    key = ot.normalize_name("ПЕРШИЙ Перший Перший")

    ot.apply_payment_values(sheet, {
        (key, date(2026, 8, 1)): ["ШП"], (key, date(2026, 8, 2)): ["БПШП"], (key, date(2026, 8, 3)): ["ВЛК"],
        (key, date(2026, 8, 4)): ["ЛМР"],
    })

    assert sheet.statuses_behind_categories == {
        (2, date(2026, 8, 1)): "ШП", (2, date(2026, 8, 2)): "БПШП", (2, date(2026, 8, 3)): "ВЛК",
        (2, date(2026, 8, 4)): "ЛМР", (2, date(2026, 8, 5)): "БПШП",
    }
    assert sheet.statuses_behind_numbers == {}


def test_apply_payment_values_keeps_no_status_behind_the_same_text(tmp_path):
    """"Повер" у клітинці - це вже сам статус."""
    header = ["ПОСАДА", "ЗВАННЯ", "ПІБ", datetime(2026, 8, 1)]
    path = _write_workbook(tmp_path / "ОБЛІК.xlsx", header, [["Посада1", "сержант", "ПЕРШИЙ Перший Перший", "РВЗ"]])
    sheet = ot.Timesheet(path, "Табель")

    ot.apply_payment_values(sheet, {(ot.normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 8, 1)): ["Повер"]})

    assert sheet.ws.cell(row=2, column=4).value == "Повер"
    assert sheet.statuses_behind_categories == {}


def test_apply_payment_values_leaves_non_default_status_untouched(base_workbook):
    sheet = ot.Timesheet(base_workbook, "Табель")
    sheet.ws.cell(row=2, column=4, value="ВП")  # ПЕРШИЙ 31.07 - нейтралізовано
    # ДРУГИЙ 31.07 = "ВП" (з base_workbook), не "РВЗ" - саме це тут і перевіряється.
    payment_values = {(ot.normalize_name("ДРУГИЙ Другий Другий"), date(2026, 7, 31)): [100]}

    unresolved = ot.apply_payment_values(sheet, payment_values)

    assert unresolved == []
    assert sheet.ws.cell(row=3, column=4).value == "ВП"


def test_apply_payment_values_overrides_vp_with_vpbp_to_the_literal_compound_text(base_workbook):
    """PAYMENT_STATUS_OVERRIDES["ВП"] (constants.py) - той самий принцип, що
    й "ШП" нижче: файл information_unit ОДНОЗНАЧНО подає "ВПБП" для тієї
    самої дати - підрозділ підтверджує категорію "100_ВПБП"
    (PAYMENT_STATUS_CONVERSIONS["ВПБП"]), тож "ВП" ЗАМІНЮЄТЬСЯ на буквальний
    текст "100_ВПБП"."""
    sheet = ot.Timesheet(base_workbook, "Табель")
    sheet.ws.cell(row=2, column=4, value="ВП")  # ПЕРШИЙ, 31.07
    payment_values = {(ot.normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 7, 31)): ["ВПБП"]}

    unresolved = ot.apply_payment_values(sheet, payment_values)

    assert unresolved == []
    assert sheet.ws.cell(row=2, column=4).value == "100_ВПБП"
    assert sheet.ws.cell(row=2, column=4).fill.fgColor.rgb == STATUS_COLORS["100_ВПБП"]


def test_apply_payment_values_overrides_vp_with_vps_to_itself(base_workbook):
    """PAYMENT_STATUS_OVERRIDES["ВП"]["ВПС"] - ідентичність: файл information_unit подає "ВПС"
    (відпустка за сімейними обставинами) для тієї самої дати - "ВП"
    замінюється на "ВПС" (без числової категорії - лише підтверджує
    конкретнішу причину)."""
    sheet = ot.Timesheet(base_workbook, "Табель")
    sheet.ws.cell(row=2, column=4, value="ВП")  # ПЕРШИЙ, 31.07
    payment_values = {(ot.normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 7, 31)): ["ВПС"]}

    unresolved = ot.apply_payment_values(sheet, payment_values)

    assert unresolved == []
    assert sheet.ws.cell(row=2, column=4).value == "ВПС"
    assert sheet.ws.cell(row=2, column=4).fill.fgColor.rgb == STATUS_COLORS["ВПС"]


def test_apply_payment_values_overrides_shp_with_bpshp_to_the_literal_compound_text(base_workbook):
    """Реальний випадок: "ШП" - день виписки з лікарні, конкретна датована
    подія щоденного рапорту, а файл information_unit ОДНОЗНАЧНО подає "БПШП"
    для тієї самої дати - підрозділ підтверджує, що ця дата вже враховується
    в категорії "100_БПШП" (PAYMENT_STATUS_CONVERSIONS["БПШП"]), тож "ШП"
    ЗАМІНЮЄТЬСЯ на буквальний текст "100_БПШП"."""
    sheet = ot.Timesheet(base_workbook, "Табель")
    sheet.ws.cell(row=2, column=4, value="ШП")  # ПЕРШИЙ, 31.07
    payment_values = {(ot.normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 7, 31)): ["БПШП"]}

    unresolved = ot.apply_payment_values(sheet, payment_values)

    assert unresolved == []
    assert sheet.ws.cell(row=2, column=4).value == "100_БПШП"
    assert sheet.ws.cell(row=2, column=4).fill.fgColor.rgb == STATUS_COLORS["100_БПШП"]


def test_apply_payment_values_overrides_vpsz_with_vpbp_to_the_literal_compound_text(base_workbook):
    """Той самий принцип, що й "ШП" -> "100_БПШП" вище, але для "ВПСЗ"
    (реальний випадок: вибуття у відпустку за станом здоров'я, конкретна
    датована подія щоденного рапорту) і "ВПБП" - файл information_unit
    ОДНОЗНАЧНО подає "ВПБП" для тієї самої дати - підрозділ підтверджує, що
    ця дата вже враховується в категорії "100_ВПБП"
    (PAYMENT_STATUS_CONVERSIONS["ВПБП"]), тож "ВПСЗ" ЗАМІНЮЄТЬСЯ на
    буквальний текст "100_ВПБП"."""
    sheet = ot.Timesheet(base_workbook, "Табель")
    sheet.ws.cell(row=2, column=4, value="ВПСЗ")  # ПЕРШИЙ, 31.07
    payment_values = {(ot.normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 7, 31)): ["ВПБП"]}

    unresolved = ot.apply_payment_values(sheet, payment_values)

    assert unresolved == []
    assert sheet.ws.cell(row=2, column=4).value == "100_ВПБП"
    assert sheet.ws.cell(row=2, column=4).fill.fgColor.rgb == STATUS_COLORS["100_ВПБП"]


@pytest.mark.parametrize("status", ["ПРВДБ", "ПРВДВЧ"])
def test_apply_payment_values_keeps_a_transfer_status_and_its_colour(base_workbook, status):
    """Рішення користувача: замість "ПРВД" - "ПРВДБ" (у підрозділи
    бригади) і "ПРВДВЧ" (в іншу в/ч): такий статус в ОБЛІК лишається як є
    (має власний колір), information_unit його не перекриває."""
    sheet = ot.Timesheet(base_workbook, "Табель")
    sheet.ws.cell(row=2, column=4, value=status)  # ПЕРШИЙ, 31.07
    payment_values = {(ot.normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 7, 31)): [status]}

    unresolved = ot.apply_payment_values(sheet, payment_values)

    assert unresolved == []
    assert sheet.ws.cell(row=2, column=4).value == status
    assert status in STATUS_COLORS


def test_apply_payment_values_colors_100_bpshp_the_same_regardless_of_path(base_workbook):
    """Реальний випадок: "100_БПШП" може з'явитись у клітинці ДВОМА РІЗНИМИ
    шляхами - напряму, коли базовий статус ВЖЕ "БПШП" (PAYMENT_STATUS_
    CONVERSIONS, фарбує ЗА СТАРИМ статусом "БПШП"), або через PAYMENT_
    STATUS_OVERRIDES, коли базовий статус "ШП", а information_unit
    підтверджує "БПШП" (фарбує ЗА НОВИМ значенням "100_БПШП"). Обидва шляхи
    МАЮТЬ давати ОДНАКОВИЙ колір для ОДНАКОВОГО тексту - інакше та сама
    клітинка "100_БПШП" виглядала б по-різному залежно від того, звідки вона
    взялась."""
    sheet = ot.Timesheet(base_workbook, "Табель")
    sheet.ws.cell(row=2, column=4, value="БПШП")  # ПЕРШИЙ, 31.07 - шлях 1: PAYMENT_STATUS_CONVERSIONS
    sheet.ws.cell(row=2, column=5, value="ШП")  # ПЕРШИЙ, 01.08 - шлях 2: PAYMENT_STATUS_OVERRIDES
    payment_values = {(ot.normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 8, 1)): ["БПШП"]}

    ot.apply_payment_values(sheet, payment_values)

    cell_via_conversion = sheet.ws.cell(row=2, column=4)
    cell_via_override = sheet.ws.cell(row=2, column=5)
    assert cell_via_conversion.value == cell_via_override.value == "100_БПШП"
    assert cell_via_conversion.fill.fgColor.rgb == cell_via_override.fill.fgColor.rgb == STATUS_COLORS["100_БПШП"]


def test_apply_payment_values_converts_ppd_to_fixed_number_unconditionally(base_workbook):
    """PAYMENT_STATUS_CONVERSIONS (constants.py) - за рішенням користувача: "ППД" завжди замінюється на ФІКСОВАНЕ число 10, незалежно
    від payment_values (не з файлів information_unit - той самий статус
    завжди дає той самий запис)."""
    sheet = ot.Timesheet(base_workbook, "Табель")
    sheet.ws.cell(row=2, column=4, value="ППД")

    unresolved = ot.apply_payment_values(sheet, payment_values={})

    assert unresolved == []
    assert sheet.ws.cell(row=2, column=4).value == 10


def test_apply_payment_values_converts_bpshp_to_literal_compound_text(base_workbook):
    """"БПШП" - за рішенням користувача, замінюється на БУКВАЛЬНИЙ
    текст "100_БПШП" (не число окремо + причина десь-інде)."""
    sheet = ot.Timesheet(base_workbook, "Табель")
    sheet.ws.cell(row=2, column=4, value="БПШП")

    unresolved = ot.apply_payment_values(sheet, payment_values={})

    assert unresolved == []
    assert sheet.ws.cell(row=2, column=4).value == "100_БПШП"


@pytest.mark.parametrize("status, expected", [
    ("ППД", 10),
    ("БПШП", "100_БПШП"),
    ("ВПБП", "100_ВПБП"),
    ("ЗВФН", "10_МЕД"),
    ("ЛМР", "10_МЕД"),
    ("ДТЛ", "10_МЕД"),
])
def test_apply_payment_values_covers_every_fixed_conversion(base_workbook, status, expected):
    """Регресійний тест на КОЖЕН рядок PAYMENT_STATUS_CONVERSIONS."""
    sheet = ot.Timesheet(base_workbook, "Табель")
    sheet.ws.cell(row=2, column=4, value=status)

    unresolved = ot.apply_payment_values(sheet, payment_values={})

    assert unresolved == []
    assert sheet.ws.cell(row=2, column=4).value == expected


def test_apply_payment_values_colors_converted_cell_with_original_status_color(base_workbook):
    """Заливка конвертованої клітинки - за КОЛИШНІМ статусом ("ППД", світло-
    сірий), а не якимось новим кольором за замовчуванням - той самий підхід,
    що й для DEFAULT_STATUS ("РВЗ") вище (заливка лишається "зеленою" й
    ПІСЛЯ підстановки числа)."""
    sheet = ot.Timesheet(base_workbook, "Табель")
    sheet.ws.cell(row=2, column=4, value="ППД")

    ot.apply_payment_values(sheet, payment_values={})

    assert sheet.ws.cell(row=2, column=4).fill.fgColor.rgb == STATUS_COLORS["ППД"]


@pytest.mark.parametrize("status", ["ЗВФН", "ЛМР", "ДТЛ"])
def test_apply_payment_values_colors_shared_conversion_target_consistently(base_workbook, status):
    """На відміну від "ППД" (ЄДИНЕ джерело для 10) - "ЗВФН"/"ЛМР" обидва ведуть
    до ОДНОГО й ТОГО САМОГО "10_МЕД" (PAYMENT_STATUS_CONVERSIONS) - заливка ТУТ
    фарбується ЗА НОВИМ значенням, а НЕ за колишнім статусом, інакше та сама
    клітинка "10_МЕД" виглядала б різними кольорами залежно від походження
    (той самий клас багу, що й "100_БПШП" раніше)."""
    sheet = ot.Timesheet(base_workbook, "Табель")
    sheet.ws.cell(row=2, column=4, value=status)

    ot.apply_payment_values(sheet, payment_values={})

    assert sheet.ws.cell(row=2, column=4).value == "10_МЕД"
    assert sheet.ws.cell(row=2, column=4).fill.fgColor.rgb == STATUS_COLORS["10_МЕД"]


def test_status_typed_in_another_case_gets_the_color_of_the_status():
    """Реальний випадок: "ПОЛОН" у resources/ОБЛІК.xlsx - колір той самий,
    що й у "полон" (поки полон для виплат ставав "100_БЗ", колір давала
    заміна); статус без кольору - без заливки."""
    assert ot._fill_for_status("ПОЛОН").fgColor.rgb == ot._fill_for_status("полон").fgColor.rgb == STATUS_COLORS["полон"]
    assert ot._fill_for_status("  інт ").fgColor.rgb == STATUS_COLORS["Інт"]
    assert ot._fill_for_status("щось інше") is None


@pytest.mark.parametrize("status", ["БЗ", "полон", "Інт"])
def test_missing_captured_and_interned_stay_three_statuses_for_payments(base_workbook, status):
    """Рішення користувача: в ОБЛІК для виплат "БЗ", "полон" та "Інт" -
    окремі статуси (колись усі троє ставали спільним "100_БЗ"; в одну
    категорію виплати їх об'єднує generator_br_and_report_for_money).
    Клітинка лишається як є - з кольором свого статусу, який їй дала
    розстановка статусів."""
    sheet = ot.Timesheet(base_workbook, "Табель")
    cell = sheet.ws.cell(row=2, column=4, value=status)
    cell.fill = ot.solid_fill(STATUS_COLORS[status])

    ot.apply_payment_values(sheet, payment_values={})

    assert (cell.value, cell.fill.fgColor.rgb) == (status, STATUS_COLORS[status])


def test_apply_payment_values_matches_conversion_status_despite_whitespace(base_workbook):
    """Реальний ризик: клітинка ОБЛІК зі статусом "БПШП " (зайвий пробіл,
    вручну введений текст) - раніше точний (не нормалізований) пошук у
    PAYMENT_STATUS_CONVERSIONS мовчки НЕ спрацьовував би, і клітинка
    лишалась би незміненою, без жодного повідомлення про помилку."""
    sheet = ot.Timesheet(base_workbook, "Табель")
    sheet.ws.cell(row=2, column=4, value="БПШП ")

    unresolved = ot.apply_payment_values(sheet, payment_values={})

    assert unresolved == []
    assert sheet.ws.cell(row=2, column=4).value == "100_БПШП"


def test_apply_payment_values_matches_override_value_despite_case_difference(base_workbook):
    """Реальний ризик: файл information_unit подає "бпшп" (інший регістр,
    ніж "БПШП" - ключ PAYMENT_STATUS_OVERRIDES["ШП"]) - без нормалізації
    override мовчки НЕ спрацював би."""
    sheet = ot.Timesheet(base_workbook, "Табель")
    sheet.ws.cell(row=2, column=4, value="ШП")
    payment_values = {(ot.normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 7, 31)): ["бпшп"]}

    unresolved = ot.apply_payment_values(sheet, payment_values)

    assert unresolved == []
    assert sheet.ws.cell(row=2, column=4).value == "100_БПШП"


def test_apply_payment_values_treats_case_varying_duplicate_values_as_agreement(base_workbook):
    """Реальний випадок: ДВА файли information_unit подають ТОЙ САМИЙ статус
    РІЗНИМ регістром ("БПШП" і "бпшп") - це ТА САМА відповідь, а не
    суперечність (на відміну від СПРАВДІ різних значень, де override не
    застосовується, а лишається на числову гілку/ручну перевірку)."""
    sheet = ot.Timesheet(base_workbook, "Табель")
    sheet.ws.cell(row=2, column=4, value="ШП")
    payment_values = {(ot.normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 7, 31)): ["БПШП", "бпшп"]}

    unresolved = ot.apply_payment_values(sheet, payment_values)

    assert unresolved == []
    assert sheet.ws.cell(row=2, column=4).value == "100_БПШП"


def test_apply_payment_values_flags_missing_payment_data(base_workbook):
    sheet = ot.Timesheet(base_workbook, "Табель")
    sheet.ws.cell(row=2, column=4, value="ВП")
    sheet.ws.cell(row=2, column=5, value="РВЗ")

    unresolved = ot.apply_payment_values(sheet, payment_values={})

    assert len(unresolved) == 1
    assert "Немає категорії виплати" in unresolved[0]["reason"]
    assert sheet.ws.cell(row=2, column=5).value == "РВЗ"  # не займаний


def test_missing_payment_data_names_the_subdivision_that_must_submit_it(tmp_path):
    """Рішення користувача: у Потребує_ручної_перевірки_виплати.txt видно, який
    підрозділ (колонка ПІДРОЗДІЛ ОБЛІК) ще не подав дані. Порожній ПІДРОЗДІЛ
    чи Табель без цієї колонки - як і раніше, просто "підрозділ"."""
    header = ["ПІДРОЗДІЛ", "ПОСАДА", "ЗВАННЯ", "ПІБ", datetime(2026, 8, 1)]
    path = _write_workbook(tmp_path / "ОБЛІК.xlsx", header, [
        [" 1  каппа ", "Посада1", "сержант", "ПЕРШИЙ Перший Перший", "РВЗ"],
        [None, "Посада2", "матрос", "ДРУГИЙ Другий Другий", "РВЗ"],
    ])

    unresolved = ot.apply_payment_values(ot.Timesheet(path, "Табель"), payment_values={})

    assert [item["reason"] for item in unresolved] == [
        "Немає категорії виплати для \"ПЕРШИЙ Перший Перший\" на 01.08.2026 - підрозділ \"1 каппа\" ще не подав дані.",
        "Немає категорії виплати для \"ДРУГИЙ Другий Другий\" на 01.08.2026 - підрозділ ще не подав дані.",
    ]
    without_column = _write_workbook(tmp_path / "без_підрозділу.xlsx", header[1:], [
        ["Посада1", "сержант", "ПЕРШИЙ Перший Перший", "РВЗ"],
    ])
    (item,) = ot.apply_payment_values(ot.Timesheet(without_column, "Табель"), payment_values={})
    assert item["reason"].endswith(" - підрозділ ще не подав дані.")


def test_apply_payment_values_fills_a_blank_cell_for_a_newly_arrived_person(base_workbook):
    """Реальний випадок, підтверджений користувачем: новоприбулу людину
    додано до роcтера, але вона В РАПОРТАХ ВЗАГАЛІ НЕ ФІГУРУЄ - усі
    колонки-дати лишились ПОРОЖНІМИ (не "РВЗ" - буквально None), лише
    information_unit подає для неї реальні дані. Порожня клітинка ТЕПЕР
    отримує категорію виплати ТИМ САМИМ шляхом, що й "РВЗ" - без жодного
    "усі колонки порожні" запису, коли ХОЧА Б ОДНА дата щось отримала."""
    sheet = ot.Timesheet(base_workbook, "Табель")
    sheet.ws.cell(row=2, column=4, value="ВП")  # ПЕРШИЙ - не "РВЗ", щоб не заважати перевірці нижче
    sheet.ws.append(["Посада3", "матрос", "ТРЕТІЙ Третій Третій", None, None, None, None, ""])
    payment_values = {(ot.normalize_name("ТРЕТІЙ Третій Третій"), date(2026, 8, 1)): [100]}

    unresolved = ot.apply_payment_values(sheet, payment_values)

    assert unresolved == []
    assert sheet.ws.cell(row=4, column=5).value == 100  # ТРЕТІЙ, 01.08 - підставлено з information_unit
    assert sheet.ws.cell(row=4, column=4).value is None  # 31.07 - і далі порожньо (немає даних саме на цю дату)


def test_apply_payment_values_applies_default_status_override_to_a_blank_cell(base_workbook):
    """Реальний випадок (баг, підтверджений користувачем на реальних даних):
    новоприбула людина, чия клітинка ПОРОЖНЯ (не "РВЗ"), а information_unit
    подає "НОВ" - замінник, який ВЖЕ працює для "РВЗ"
    (PAYMENT_STATUS_OVERRIDES[DEFAULT_STATUS]["НОВ"] = 10, той самий шлях, що
    й "БЗВП"/"Адап"). Порожня клітинка МАЄ шукати той самий override_map, що
    й "РВЗ" (не "свій" відсутній запис для None) - інакше "НОВ" мовчки
    "падав" би в "не єдине числове значення" на КОЖНУ дату, попри те, що це
    ОДНОЗНАЧНИЙ, відомий замінник."""
    sheet = ot.Timesheet(base_workbook, "Табель")
    sheet.ws.cell(row=2, column=4, value="ВП")  # ПЕРШИЙ - не "РВЗ", щоб не заважати перевірці нижче
    sheet.ws.append(["Посада3", "матрос", "ТРЕТІЙ Третій Третій", None, None, None, None, ""])
    payment_values = {(ot.normalize_name("ТРЕТІЙ Третій Третій"), date(2026, 8, 1)): ["НОВ"]}

    unresolved = ot.apply_payment_values(sheet, payment_values)

    assert unresolved == []
    assert sheet.ws.cell(row=4, column=5).value == 10


def test_apply_payment_values_applies_conversion_to_a_blank_cell(base_workbook):
    """Реальний випадок (баг, підтверджений користувачем на реальних
    даних): новоприбула людина, чия клітинка ПОРОЖНЯ - information_unit
    подає "ВПБП" (ключ PAYMENT_STATUS_CONVERSIONS, не PAYMENT_STATUS_
    OVERRIDES) - конвертується на "100_ВПБП", той самий факт, що й коли
    роcтерова клітинка сама писала б "ВПБП" напряму."""
    sheet = ot.Timesheet(base_workbook, "Табель")
    sheet.ws.cell(row=2, column=4, value="ВП")  # ПЕРШИЙ - не "РВЗ", щоб не заважати перевірці нижче
    sheet.ws.append(["Посада3", "матрос", "ТРЕТІЙ Третій Третій", None, None, None, None, ""])
    payment_values = {(ot.normalize_name("ТРЕТІЙ Третій Третій"), date(2026, 8, 1)): ["ВПБП"]}

    unresolved = ot.apply_payment_values(sheet, payment_values)

    assert unresolved == []
    assert sheet.ws.cell(row=4, column=5).value == "100_ВПБП"


def test_apply_payment_values_applies_an_unmapped_status_text_to_a_blank_cell_silently(base_workbook):
    """Реальний випадок (баг, підтверджений користувачем на реальних
    даних): новоприбула людина, чия клітинка ПОРОЖНЯ - information_unit
    ОДНОСТАЙНО подає "СЗЧ" - НЕ число, НЕ ключ PAYMENT_STATUS_CONVERSIONS/
    PAYMENT_STATUS_OVERRIDES[DEFAULT_STATUS], АЛЕ сам по собі - змістовний,
    розпізнаваний статус (STATUS_COLORS). Для ПОРОЖНЬОЇ клітинки - за рішенням користувача - застосовується НАПРЯМУ, буквальним
    текстом, БЕЗ жодного запису на ручну перевірку (на відміну від "РВЗ",
    де той самий випадок і далі лишається на ручну перевірку - див. тест
    нижче)."""
    sheet = ot.Timesheet(base_workbook, "Табель")
    sheet.ws.cell(row=2, column=4, value="ВП")  # ПЕРШИЙ - не "РВЗ", щоб не заважати перевірці нижче
    sheet.ws.append(["Посада3", "матрос", "ТРЕТІЙ Третій Третій", None, None, None, None, ""])
    payment_values = {(ot.normalize_name("ТРЕТІЙ Третій Третій"), date(2026, 8, 1)): ["СЗЧ"]}

    unresolved = ot.apply_payment_values(sheet, payment_values)

    assert unresolved == []
    assert sheet.ws.cell(row=4, column=5).value == "СЗЧ"


def test_apply_payment_values_leaves_a_blank_cell_untouched_on_a_genuine_conflict(base_workbook):
    """Той самий "порожня клітинка" сценарій, але information_unit подає
    ДВА РІЗНІ, суперечливі значення для ОДНІЄЇ дати ("ВП" і "СЗЧ" - ні одне
    з них не "перемагає", жодного запису PAYMENT_STATUS_PRIORITY для цієї
    пари) - немає підстави вибрати ЯКЕСЬ одне, клітинка лишається
    порожньою, і, БЕЗ запису на ручну
    перевірку на ЦЮ дату (як і "не вистачає даних" вище)."""
    sheet = ot.Timesheet(base_workbook, "Табель")
    sheet.ws.cell(row=2, column=4, value="ВП")  # ПЕРШИЙ - не "РВЗ", щоб не заважати перевірці нижче
    sheet.ws.append(["Посада3", "матрос", "ТРЕТІЙ Третій Третій", None, None, None, None, ""])
    payment_values = {(ot.normalize_name("ТРЕТІЙ Третій Третій"), date(2026, 8, 1)): ["ВП", "СЗЧ"]}

    unresolved = ot.apply_payment_values(sheet, payment_values)

    assert len(unresolved) == 1  # лише підсумковий "усі колонки порожні"
    assert "порожні" in unresolved[0]["reason"]
    assert sheet.ws.cell(row=4, column=5).value is None


def test_apply_payment_values_reports_a_person_whose_entire_row_stays_empty(base_workbook):
    """Той самий новоприбулий сценарій, але information_unit ТЕЖ не подає
    ЖОДНОГО значення для ЖОДНОЇ дати - ось тоді дійсно нема на чому
    будувати подальшу обробку, тож ОДИН явний запис на ручну перевірку
    (а НЕ по одному запису "Немає категорії виплати" на КОЖНУ з 4 порожніх
    колонок-дат - надто галасливо)."""
    sheet = ot.Timesheet(base_workbook, "Табель")
    sheet.ws.cell(row=2, column=4, value="ВП")  # ПЕРШИЙ - не "РВЗ", щоб не заважати перевірці нижче
    sheet.ws.append(["Посада3", "матрос", "ТРЕТІЙ Третій Третій", None, None, None, None, ""])

    unresolved = ot.apply_payment_values(sheet, payment_values={})

    assert len(unresolved) == 1
    assert "ТРЕТІЙ Третій Третій" in unresolved[0]["reason"]
    assert "порожні" in unresolved[0]["reason"]
    assert sheet.ws.cell(row=2, column=4).value == "ВП"  # ПЕРШИЙ не постраждав


def test_apply_payment_values_flags_conflicting_numbers_from_different_files(base_workbook):
    sheet = ot.Timesheet(base_workbook, "Табель")
    sheet.ws.cell(row=2, column=4, value="ВП")
    sheet.ws.cell(row=2, column=5, value="РВЗ")
    payment_values = {(ot.normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 8, 1)): [100, 30]}

    unresolved = ot.apply_payment_values(sheet, payment_values)

    assert len(unresolved) == 1
    assert "не єдине числове значення" in unresolved[0]["reason"]
    assert sheet.ws.cell(row=2, column=5).value == "РВЗ"


def test_apply_payment_values_resolves_bz_vs_rozp_conflict_using_priority(base_workbook):
    """PAYMENT_STATUS_PRIORITY (constants.py, керовано користувачем
    самостійно) - реальний випадок, підтверджений користувачем: РІЗНІ файли
    information_unit подають суперечливі текстові статуси "БЗ" і "Розп" для
    ОДНІЄЇ людини й дати - на відміну від звичайної суперечності
    (test_apply_payment_values_flags_conflicting_numbers_from_different_files
    вище), ЦЯ пара МАЄ визначеного переможця ("БЗ") -
    _resolve_value_priority_conflict РОЗВ'ЯЗУЄ конфлікт автоматично ДО
    подальшої обробки, тож unresolved-запис (якщо він таки трапиться) згадує
    ЛИШЕ переможця "БЗ", а не обидва сирі суперечливі значення. "БЗ" сам по
    собі НЕ зареєстрований ключ PAYMENT_STATUS_OVERRIDES[DEFAULT_STATUS]
    (лише "БЗВП" там є) і не число - тож ОСТАТОЧНО все одно лишається на
    ручну перевірку, а не підставляється мовчки в "РВЗ"."""
    sheet = ot.Timesheet(base_workbook, "Табель")
    sheet.ws.cell(row=2, column=4, value="ВП")
    sheet.ws.cell(row=2, column=5, value="РВЗ")
    payment_values = {(ot.normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 8, 1)): ["БЗ", "Розп"]}

    unresolved = ot.apply_payment_values(sheet, payment_values)

    assert len(unresolved) == 1
    assert "['БЗ']" in unresolved[0]["reason"]
    assert "Розп" not in unresolved[0]["reason"]
    assert sheet.ws.cell(row=2, column=5).value == "РВЗ"


def test_apply_payment_values_flags_non_numeric_value(base_workbook):
    sheet = ot.Timesheet(base_workbook, "Табель")
    sheet.ws.cell(row=2, column=4, value="ВП")
    sheet.ws.cell(row=2, column=5, value="РВЗ")
    payment_values = {(ot.normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 8, 1)): ["ВП"]}

    unresolved = ot.apply_payment_values(sheet, payment_values)

    assert len(unresolved) == 1
    assert "не єдине числове значення" in unresolved[0]["reason"]
    assert sheet.ws.cell(row=2, column=5).value == "РВЗ"


def test_apply_payment_values_applies_when_duplicate_files_agree(base_workbook):
    sheet = ot.Timesheet(base_workbook, "Табель")
    sheet.ws.cell(row=2, column=4, value="ВП")
    sheet.ws.cell(row=2, column=5, value="РВЗ")
    payment_values = {(ot.normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 8, 1)): [100, 100]}

    unresolved = ot.apply_payment_values(sheet, payment_values)

    assert unresolved == []
    assert sheet.ws.cell(row=2, column=5).value == 100


def test_apply_payment_values_overrides_status_when_information_unit_gives_a_more_specific_reason(base_workbook):
    """PAYMENT_STATUS_OVERRIDES (constants.py) - реальний випадок:
    "ВД" (відрядження) в ОБЛІК, а файл information_unit
    ОДНОЗНАЧНО каже "Навч" (навчання) для тієї самої дати - підрозділ
    уточнює РЕАЛЬНУ причину, тож "ВД" замінюється на "Навч"."""
    sheet = ot.Timesheet(base_workbook, "Табель")
    sheet.ws.cell(row=2, column=4, value="ВД")  # ПЕРШИЙ, 31.07
    payment_values = {(ot.normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 7, 31)): ["Навч"]}

    unresolved = ot.apply_payment_values(sheet, payment_values)

    assert unresolved == []
    assert sheet.ws.cell(row=2, column=4).value == "Навч"


def test_apply_payment_values_leaves_vd_unchanged_for_unmapped_information_unit_value(base_workbook):
    """PAYMENT_STATUS_OVERRIDES["ВД"] (constants.py) має лише "Навч"/"ВД" як
    визнані замінники - "БЗВП" серед них НЕМАЄ. Для "ВД"-подібних статусів
    (на відміну від DEFAULT_STATUS) apply_payment_values навмисно М'ЯКШИЙ:
    значення, якого немає серед ключів мапи, лишає статус як є, БЕЗ жодного
    запису на ручну перевірку ("ВД" сам собою не потребує уваги, це не "ще
    не визначений" стан) - на відміну від "РВЗ", де таке саме значення
    потрапило б в unresolved."""
    sheet = ot.Timesheet(base_workbook, "Табель")
    sheet.ws.cell(row=2, column=4, value="ВД")  # ПЕРШИЙ, 31.07
    payment_values = {(ot.normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 7, 31)): ["БЗВП"]}

    unresolved = ot.apply_payment_values(sheet, payment_values)

    assert unresolved == []
    assert sheet.ws.cell(row=2, column=4).value == "ВД"


def test_apply_payment_values_overrides_status_colors_cell_with_the_new_statuss_color(base_workbook):
    sheet = ot.Timesheet(base_workbook, "Табель")
    sheet.ws.cell(row=2, column=4, value="ВД")
    payment_values = {(ot.normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 7, 31)): ["Навч"]}

    ot.apply_payment_values(sheet, payment_values)

    assert sheet.ws.cell(row=2, column=4).fill.fgColor.rgb == STATUS_COLORS["Навч"]


def test_apply_payment_values_leaves_override_eligible_status_untouched_without_matching_data(base_workbook):
    """Немає даних information_unit узагалі для цієї людини й дати - "ВД"
    лишається як є, БЕЗ жодного запису на ручну перевірку (на відміну від
    DEFAULT_STATUS - "ВД" сам собою не є "ще не визначеним" станом, що
    потребує уваги)."""
    sheet = ot.Timesheet(base_workbook, "Табель")
    sheet.ws.cell(row=2, column=4, value="ВД")

    unresolved = ot.apply_payment_values(sheet, payment_values={})

    assert unresolved == []
    assert sheet.ws.cell(row=2, column=4).value == "ВД"


def test_apply_payment_values_leaves_override_eligible_status_untouched_when_value_is_not_accepted(base_workbook):
    """Файл information_unit подає щось ІНШЕ, ніж прийнятний замінник для
    "ВД" (PAYMENT_STATUS_OVERRIDES["ВД"] - лише "Навч") - "ВД" лишається як
    є, без заміни й без запису на ручну перевірку."""
    sheet = ot.Timesheet(base_workbook, "Табель")
    sheet.ws.cell(row=2, column=4, value="ВД")
    payment_values = {(ot.normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 7, 31)): ["ШП"]}

    unresolved = ot.apply_payment_values(sheet, payment_values)

    assert unresolved == []
    assert sheet.ws.cell(row=2, column=4).value == "ВД"


def test_apply_payment_values_leaves_override_eligible_status_untouched_on_conflicting_data(base_workbook):
    """Кілька РІЗНИХ значень з різних файлів (навіть якщо ОДНЕ з них -
    прийнятний замінник) - неоднозначно, "ВД" лишається як є."""
    sheet = ot.Timesheet(base_workbook, "Табель")
    sheet.ws.cell(row=2, column=4, value="ВД")
    payment_values = {(ot.normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 7, 31)): ["Навч", "ШП"]}

    unresolved = ot.apply_payment_values(sheet, payment_values)

    assert unresolved == []
    assert sheet.ws.cell(row=2, column=4).value == "ВД"


def test_apply_payment_values_overrides_default_status_with_bzvp_to_the_number_10(base_workbook):
    """PAYMENT_STATUS_OVERRIDES[DEFAULT_STATUS] (constants.py) - "РВЗ" (ще
    не визначено), а файл information_unit ОДНОЗНАЧНО каже "БЗВП" для тієї
    самої дати - це, по суті, ТА САМА причина, що й "ППД" (категорія виплати
    10), тож замінюється на ЧИСЛО 10 (а не на буквальний текст "БЗВП"),
    ЗАМІСТЬ запису на ручну перевірку. Заливка - за DEFAULT_STATUS (як і в
    числовій гілці), бо саме число кольору не має."""
    sheet = ot.Timesheet(base_workbook, "Табель")
    sheet.ws.cell(row=2, column=4, value="ВП")  # ПЕРШИЙ 31.07 - нейтралізовано, поза увагою цього тесту
    sheet.ws.cell(row=2, column=5, value="РВЗ")  # ПЕРШИЙ, 01.08
    payment_values = {(ot.normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 8, 1)): ["БЗВП"]}

    unresolved = ot.apply_payment_values(sheet, payment_values)

    assert unresolved == []
    assert sheet.ws.cell(row=2, column=5).value == 10
    assert sheet.ws.cell(row=2, column=5).fill.fgColor.rgb == STATUS_COLORS[10]


def test_apply_payment_values_overrides_default_status_with_adap_to_the_number_10(base_workbook):
    """Реальні файли resources/information_unit пишуть цей статус САМЕ як
    "Адап" (без крапки, на відміну від "Адап." зі STATUS_MEANINGS/
    STATUS_COLORS) - приймається так, як реально надходить, і, так само як
    "БЗВП", замінюється на ЧИСЛО 10 (та сама причина - категорія виплати),
    а не на буквальний текст "Адап"."""
    sheet = ot.Timesheet(base_workbook, "Табель")
    sheet.ws.cell(row=2, column=4, value="ВП")  # ПЕРШИЙ 31.07 - нейтралізовано, поза увагою цього тесту
    sheet.ws.cell(row=2, column=5, value="РВЗ")
    payment_values = {(ot.normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 8, 1)): ["Адап"]}

    unresolved = ot.apply_payment_values(sheet, payment_values)

    assert unresolved == []
    assert sheet.ws.cell(row=2, column=5).value == 10
    assert sheet.ws.cell(row=2, column=5).fill.fgColor.rgb == STATUS_COLORS[10]


@pytest.mark.parametrize("status,expected", [("НОВ", 10), ("ЛМР", "10_МЕД"), ("ЗВФН", "10_МЕД")])
def test_apply_payment_values_overrides_default_status_with_its_payment_category(base_workbook, status, expected):
    """PAYMENT_STATUS_OVERRIDES[DEFAULT_STATUS]: "НОВ" -> число 10, "ЛМР" -> код "10_МЕД"
    (категорія виплати медиків - окремий код, а не число 10, як і "ШП"/"ВЛК" в тому ж
    словнику). Обидва - той самий шлях категорії виплати, а НЕ буквальний текст статусу."""
    sheet = ot.Timesheet(base_workbook, "Табель")
    sheet.ws.cell(row=2, column=4, value="ВП")  # ПЕРШИЙ 31.07 - нейтралізовано, поза увагою цього тесту
    sheet.ws.cell(row=2, column=5, value="РВЗ")
    payment_values = {(ot.normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 8, 1)): [status]}

    unresolved = ot.apply_payment_values(sheet, payment_values)

    assert unresolved == []
    assert sheet.ws.cell(row=2, column=5).value == expected
    assert sheet.ws.cell(row=2, column=5).fill.fgColor.rgb == STATUS_COLORS[expected]


@pytest.mark.parametrize("cell_status,payment,expected", [
    ("Адап", [100], 10),        # реальний випадок: Адап увесь місяць, підрозділ подає 100
    ("НОВ", [170], 10),
    ("БЗВП", [30], 10),
    ("Ррез", [100], "Ррез"),    # реальний випадок, написання "Ррез" - той самий статус
    ("Адап", [10], 10),
    ("РТГр", [100], "РТГр"),
])
def test_apply_payment_values_keeps_a_newcomer_or_reserve_status_against_a_regular_category(
        base_workbook, cell_status, payment, expected):
    """Рішення користувача 28.11.2026 (замість колишнього "командир подавав все
    правильно", коли категорія підрозділу мовчки записувалась): новоприбулі
    (Адап/НОВ/БЗВП) і резерв (РРез), а підрозділ подає звичайну категорію
    виплати (100/30/70/170), - не заміна: новоприбулий отримує "Якщо
    підрозділ не уточнив" (10), резерв лишається як є, а різниця з файлом -
    розбіжність (test_payment_mismatch_checker)."""
    sheet = ot.Timesheet(base_workbook, "Табель")
    sheet.ws.cell(row=2, column=4, value="ВП")  # ПЕРШИЙ 31.07 - нейтралізовано, поза увагою цього тесту
    sheet.ws.cell(row=2, column=5, value=cell_status)
    payment_values = {(ot.normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 8, 1)): payment}

    ot.apply_payment_values(sheet, payment_values)

    assert sheet.ws.cell(row=2, column=5).value == expected


@pytest.mark.parametrize("cell_status,payment,expected", [
    ("БПШП", None, "100_БПШП"),  # наявний статус конвертується: гілка конвертації клітинки
    (None, ["ППД"], 10),         # порожня клітинка + конвертоване значення
    ("РВЗ", ["ЛМР"], "10_МЕД"),  # перевизначення за замовчуванням
    (None, ["ВП"], "ВП"),        # порожня клітинка + текстовий статус без конвертації
    (None, [30], 30),            # порожня клітинка + число
])
def test_apply_payment_values_writes_the_value_even_without_a_fill_color(base_workbook, monkeypatch, cell_status, payment, expected):
    """Для значення, якому немає кольору (_fill_for_status -> None), клітинка все одно
    отримує значення - заливка просто не ставиться."""
    monkeypatch.setattr(ot, "_fill_for_status", lambda status: None)
    sheet = ot.Timesheet(base_workbook, "Табель")
    sheet.ws.cell(row=2, column=4, value="ВП")  # ПЕРШИЙ 31.07 - нейтралізовано, поза увагою цього тесту
    sheet.ws.cell(row=2, column=5, value=cell_status)
    payment_values = {} if payment is None else {(ot.normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 8, 1)): payment}

    unresolved = ot.apply_payment_values(sheet, payment_values)

    assert unresolved == []
    assert sheet.ws.cell(row=2, column=5).value == expected


@pytest.mark.parametrize("unit_status,expected", [("БПШП", "100_ДТЛ"), ("ВПБП", "100_ВПБП"), ("ДТЛ", "10_МЕД")])
def test_dtl_after_combat_wound_is_paid_as_hundred(base_workbook, unit_status, expected):
    """Рішення користувача 22.12.2026: ДТЛ - 10_МЕД (лікування через хворобу,
    п.11 розд. XXXIV наказу 260 - 100 тис. лише після бойового поранення).
    Підрозділ подає БПШП - ДТЛ після поранення: "100_ДТЛ" (пункт книги
    money-проєкту про лікування понад 4 місяці після поранення); ВПБП -
    "100_ВПБП"."""
    sheet = ot.Timesheet(base_workbook, "Табель")
    sheet.ws.cell(row=2, column=4, value="ВП")  # ПЕРШИЙ 31.07 - нейтралізовано, поза увагою цього тесту
    sheet.ws.cell(row=2, column=5, value="ДТЛ")
    payment_values = {(ot.normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 8, 1)): [unit_status]}

    unresolved = ot.apply_payment_values(sheet, payment_values)

    assert unresolved == []
    assert sheet.ws.cell(row=2, column=5).value == expected


def test_apply_payment_values_leaves_a_status_without_an_override_as_is(base_workbook):
    """Статус клітинки, для якого немає перевизначення (і він не РВЗ), лишається як є -
    навіть коли information_unit дає значення на цю дату."""
    sheet = ot.Timesheet(base_workbook, "Табель")
    sheet.ws.cell(row=2, column=4, value="ВП")  # ПЕРШИЙ 31.07 - нейтралізовано, поза увагою цього тесту
    sheet.ws.cell(row=2, column=5, value="Навч")  # немає власного перевизначення для непорожньої клітинки
    payment_values = {(ot.normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 8, 1)): ["ППД"]}

    unresolved = ot.apply_payment_values(sheet, payment_values)

    assert unresolved == []
    assert sheet.ws.cell(row=2, column=5).value == "Навч"


def test_apply_payment_values_overrides_default_status_with_literal_text(base_workbook):
    """На відміну від "БЗВП"/"Адап"/"НОВ" (замінюються на ЧИСЛО 10) -
    "Повер" замінює "РВЗ" на буквальний ТЕКСТ (та сама логіка, що й "ВД" ->
    "Навч") - PAYMENT_STATUS_OVERRIDES[DEFAULT_STATUS] мапить КОЖЕН ключ на
    ВЛАСНЕ значення для запису, не всі на одне й те саме."""
    sheet = ot.Timesheet(base_workbook, "Табель")
    sheet.ws.cell(row=2, column=4, value="ВП")  # ПЕРШИЙ 31.07 - нейтралізовано, поза увагою цього тесту
    sheet.ws.cell(row=2, column=5, value="РВЗ")
    payment_values = {(ot.normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 8, 1)): ["Повер"]}

    unresolved = ot.apply_payment_values(sheet, payment_values)

    assert unresolved == []
    assert sheet.ws.cell(row=2, column=5).value == "Повер"
    assert sheet.ws.cell(row=2, column=5).fill.fgColor.rgb == STATUS_COLORS["Повер"]


def _one_day_payment(tmp_path, status, submitted):
    """Табель одного дня зі статусом status після apply_payment_values; submitted -
    що подає підрозділ (None - нічого)."""
    path = _write_workbook(tmp_path / "ОБЛІК.xlsx", ["ПОСАДА", "ЗВАННЯ", "ПІБ", datetime(2026, 8, 1)], [
        ["Посада1", "сержант", "ПЕРШИЙ Перший Перший", status],
    ])
    sheet = ot.Timesheet(path, "Табель")
    key = (ot.normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 8, 1))
    ot.apply_payment_values(sheet, {} if submitted is None else {key: submitted})
    return sheet


@pytest.mark.parametrize("status", ["ЗВФН", "ЛМР", " лмр "])
@pytest.mark.parametrize("submitted", [None, ["ШП"], ["ЛМР"], ["ЗВФН"], ["ВП"], [100], ["ШП", "ВЛК"]])
def test_medical_status_always_becomes_10_med(tmp_path, status, submitted):
    """Рішення користувача, реальний випадок: у Табелі ЛМР, підрозділ подає ШП, і
    клітинка лишалась текстом. Такої категорії money-проєкт не знає, тож ці дні
    випадали б із виплат."""
    sheet = _one_day_payment(tmp_path, status, submitted)

    cell = sheet.ws.cell(row=2, column=4)
    assert cell.value == "10_МЕД"
    assert cell.fill.fgColor.rgb == STATUS_COLORS["10_МЕД"]


def _priority(monkeypatch, *rows):
    """Рядки таблиці "Пріоритет статусів" ((статус, інший статус, переможець), ...)."""
    monkeypatch.setattr(ot, "_NORMALIZED_PAYMENT_STATUS_PRIORITY", {
        frozenset({ot._normalize_status_text(first), ot._normalize_status_text(second)}): winner
        for first, second, winner in rows
    })


@pytest.mark.parametrize("submitted", [["БПШП"], ["бпшп "], ["БПШП", "БПШП"]])
def test_unit_status_that_wins_by_priority_replaces_the_oblik_status(tmp_path, monkeypatch, submitted):
    """Рішення користувача, реальний випадок: в ОБЛІК "ЛМР" (з рапорту),
    командир роти подає "БПШП" - за рядком "ЛМР | БПШП | БПШП" таблиці
    "Пріоритет статусів" правильним є БПШП, тож у ОБЛІК для виплат -
    "Записати завжди" БПШП (100_БПШП), а не ЛМР (10_МЕД)."""
    _priority(monkeypatch, ("ЛМР", "БПШП", "БПШП"))

    sheet = _one_day_payment(tmp_path, "ЛМР", submitted)

    cell = sheet.ws.cell(row=2, column=4)
    assert cell.value == "100_БПШП"
    assert cell.fill.fgColor.rgb == STATUS_COLORS["100_БПШП"]
    assert sheet.statuses_behind_categories == {(2, date(2026, 8, 1)): "БПШП"}


@pytest.mark.parametrize("rows, submitted", [
    ((), ["БПШП"]),  # пари в таблиці немає - як і раніше 10_МЕД
    ((("ЛМР", "БПШП", "ЛМР"),), ["БПШП"]),  # переміг статус ОБЛІК
    ((("ЛМР", "БПШП", "БПШП"),), ["БПШП", "ШП"]),  # файли не одностайні
    ((("ЛМР", "БПШП", "БПШП"),), ["ШП"]),  # подано інше
    ((("ЛМР", "БПШП", "БПШП"),), None),  # нічого не подано
])
def test_oblik_status_stays_unless_the_unit_status_wins_by_priority(tmp_path, monkeypatch, rows, submitted):
    _priority(monkeypatch, *rows)

    assert _one_day_payment(tmp_path, "ЛМР", submitted).ws.cell(row=2, column=4).value == "10_МЕД"


def _override(monkeypatch, status, mapping):
    """Рядки таблиці "Заміни для виплат" для статусу status ({подає підрозділ: записати})."""
    monkeypatch.setattr(ot, "_NORMALIZED_PAYMENT_STATUS_OVERRIDES", {
        **ot._NORMALIZED_PAYMENT_STATUS_OVERRIDES, ot._normalize_status_text(status): ot._normalized_lookup(mapping),
    })


@pytest.mark.parametrize("submitted", [["БПШП"], [" бпшп"], ["БПШП", "БПШП"]])
def test_explicit_override_row_beats_the_fixed_payment_value(tmp_path, monkeypatch, submitted):
    """Рішення користувача, реальний випадок: рядок "ЛМР | БПШП | 100_БПШП"
    таблиці "Заміни для виплат" не діяв - "Записати завжди" (ЛМР -> 10_МЕД)
    перевірявся раніше, і клітинка ставала 10_МЕД."""
    _override(monkeypatch, "ЛМР", {"БПШП": "100_БПШП"})

    sheet = _one_day_payment(tmp_path, "ЛМР", submitted)

    cell = sheet.ws.cell(row=2, column=4)
    assert cell.value == "100_БПШП"
    assert cell.fill.fgColor.rgb == STATUS_COLORS["100_БПШП"]
    assert sheet.statuses_behind_categories == {(2, date(2026, 8, 1)): "БПШП"}


@pytest.mark.parametrize("submitted", [None, ["ШП"], ["ЛМР"], ["БПШП", "ШП"], [100]])
def test_fixed_payment_value_stays_without_a_matching_override_row(tmp_path, monkeypatch, submitted):
    """Немає рядка саме для того, що подав підрозділ (чи файли не
    одностайні) - як і раніше "Записати завжди"."""
    _override(monkeypatch, "ЛМР", {"БПШП": "100_БПШП"})

    assert _one_day_payment(tmp_path, "ЛМР", submitted).ws.cell(row=2, column=4).value == "10_МЕД"


def test_unit_status_without_own_payment_value_is_written_as_is(tmp_path, monkeypatch):
    """Переможець без "Записати завжди" (напр. уже категорія) пишеться як є."""
    _priority(monkeypatch, ("Розп", "100_БПШП", "100_БПШП"))

    assert _one_day_payment(tmp_path, "Розп", ["100_БПШП"]).ws.cell(row=2, column=4).value == "100_БПШП"


@pytest.mark.parametrize("status", ["ЗВФН", "ЛМР"])
def test_status_behind_10_med_is_remembered(tmp_path, status):
    """Звіти показують статус, а не код виплати."""
    assert _one_day_payment(tmp_path, status, None).statuses_behind_categories == {(2, date(2026, 8, 1)): status}


@pytest.mark.parametrize("status", ["НОВ", "Адап", "БЗВП", " нов "])
@pytest.mark.parametrize("submitted", [None, ["НОВ"], ["Адап"], ["БЗВП"], [10], ["ВП"], [100, 30]])
def test_newcomer_status_becomes_10(tmp_path, status, submitted):
    """Рішення користувача, реальний випадок: у Табелі НОВ, підрозділ подає БЗВП чи
    НОВ, і клітинка лишалась текстом (151 день)."""
    sheet = _one_day_payment(tmp_path, status, submitted)

    cell = sheet.ws.cell(row=2, column=4)
    assert cell.value == 10
    assert cell.fill.fgColor.rgb == STATUS_COLORS[10]


@pytest.mark.parametrize("status", ["НОВ", "Адап", "БЗВП"])
def test_status_behind_a_newcomer_10_is_remembered(tmp_path, status):
    """10 - лише вид оплати, звіти показують статус (рішення користувача)."""
    sheet = _one_day_payment(tmp_path, status, ["БЗВП"])

    assert sheet.statuses_behind_numbers == {(2, date(2026, 8, 1)): status}


@pytest.mark.parametrize("status", ["НОВ", "Адап", "БЗВП"])
@pytest.mark.parametrize("category", [100, 30, 70, 170])
def test_regular_category_from_the_unit_does_not_end_a_newcomer_status(tmp_path, status, category):
    """Рішення користувача 28.11.2026 (колись - навпаки, категорія підрозділу
    записувалась): у ОБЛІК для виплат 10, а різниця з файлом - розбіжність."""
    assert _one_day_payment(tmp_path, status, [category]).ws.cell(row=2, column=4).value == 10


@pytest.mark.parametrize("status,submitted", [("РРез", ["Ррез"]), ("Ррез", None), ("РТГр", [100]), ("ВП", None)])
def test_other_statuses_stay_text(tmp_path, status, submitted):
    """Запасне 10 лише для новоприбулих: резерв, наприклад, не оплачується."""
    assert _one_day_payment(tmp_path, status, submitted).ws.cell(row=2, column=4).value == status


@pytest.mark.parametrize("information_unit_status", ["ПРВДБ", "ПРВДВЧ"])
def test_apply_payment_values_overrides_default_status_with_a_transfer_status(base_workbook, information_unit_status):
    """Новоприбула людина (порожня клітинка - той самий шлях, що й "РВЗ") -
    information_unit ОДНОЗНАЧНО каже "ПРВДБ"/"ПРВДВЧ" - записується як є."""
    sheet = ot.Timesheet(base_workbook, "Табель")
    sheet.ws.cell(row=2, column=4, value="ВП")  # ПЕРШИЙ - не "РВЗ", щоб не заважати перевірці нижче
    sheet.ws.append(["Посада3", "матрос", "ТРЕТІЙ Третій Третій", None, None, None, None, ""])
    payment_values = {(ot.normalize_name("ТРЕТІЙ Третій Третій"), date(2026, 8, 1)): [information_unit_status]}

    unresolved = ot.apply_payment_values(sheet, payment_values)

    assert unresolved == []
    assert sheet.ws.cell(row=4, column=5).value == information_unit_status


@pytest.mark.parametrize("old_spelling", ["ПРВД", "Перевд.", "Првд"])
def test_apply_payment_values_does_not_guess_the_kind_of_transfer_from_old_spellings(base_workbook, old_spelling):
    """Колишній "ПРВД" і його написання не кажуть, куди переведено (бригада
    чи інша в/ч) - за рішенням користувача "ПРВД" видалено, тож для
    "РВЗ" такий текст від information_unit не підставляється, а лишається на
    перевірку."""
    sheet = ot.Timesheet(base_workbook, "Табель")  # ПЕРШИЙ, 31.07 - "РВЗ"
    payment_values = {(ot.normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 7, 31)): [old_spelling]}

    unresolved = ot.apply_payment_values(sheet, payment_values)

    assert sheet.ws.cell(row=2, column=4).value == DEFAULT_STATUS
    assert any("ПЕРШИЙ" in str(item.get("reason", "")) for item in unresolved)


def test_apply_payment_values_still_applies_a_number_when_default_status_has_no_text_override(base_workbook):
    """Регресія: "РВЗ" + ЧИСЛО (без жодного текстового замінника серед
    значень) - і далі застосовується як РАНІШЕ (числова гілка), новий
    override-шлях не мав цього зламати."""
    sheet = ot.Timesheet(base_workbook, "Табель")
    sheet.ws.cell(row=2, column=4, value="ВП")  # ПЕРШИЙ 31.07 - нейтралізовано, поза увагою цього тесту
    sheet.ws.cell(row=2, column=5, value="РВЗ")
    payment_values = {(ot.normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 8, 1)): [100]}

    unresolved = ot.apply_payment_values(sheet, payment_values)

    assert unresolved == []
    assert sheet.ws.cell(row=2, column=5).value == 100


def test_apply_payment_values_flags_default_status_when_override_text_conflicts_with_a_number(base_workbook):
    """"РВЗ" з ДВОМА різними значеннями від різних файлів - одне число, одне
    - прийнятний текстовий замінник - неоднозначно (справжня суперечність
    між підрозділами), тож лишається на ручну перевірку, а не мовчки
    застосовується одне з двох."""
    sheet = ot.Timesheet(base_workbook, "Табель")
    sheet.ws.cell(row=2, column=4, value="ВП")  # ПЕРШИЙ 31.07 - нейтралізовано, поза увагою цього тесту
    sheet.ws.cell(row=2, column=5, value="РВЗ")
    payment_values = {(ot.normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 8, 1)): [100, "БЗВП"]}

    unresolved = ot.apply_payment_values(sheet, payment_values)

    assert len(unresolved) == 1
    assert "не єдине числове значення" in unresolved[0]["reason"]
    assert sheet.ws.cell(row=2, column=5).value == "РВЗ"


def test_strip_external_links_clears_the_external_links_list():
    """Реальний випадок: resources/ОБЛІК.xlsx має осиротіле зовнішнє
    посилання (Excel External Reference - залишок від колись видаленого
    Data Validation, що вказувала на конкретний, застарілий файл
    information_unit) - openpyxl НЕ вміє коректно перезберегти книгу з таким
    посиланням (Excel потім показує "Знайдено проблему з вмістом" при
    відкритті результату), тож _strip_external_links прибирає його
    БЕЗУМОВНО - жодна формула/правило цим посиланням фактично не
    користується."""
    wb = Workbook()
    wb._external_links = ["осиротіле посилання"]  # pyright: ignore[reportAttributeAccessIssue]

    ot._strip_external_links(wb)

    assert wb._external_links == []  # pyright: ignore[reportAttributeAccessIssue]


def _workbook_xml(path):
    with zipfile.ZipFile(path) as book:
        return book.read("xl/workbook.xml").decode("utf-8")


def test_save_removes_names_that_point_to_the_removed_external_links(base_workbook, tmp_path):
    """Реальний випадок: імена на [1] і [2] лишались після видалення зв'язків,
    і Excel показував "виявлено проблему із вмістом". Без таких імен той самий
    файл відкривався."""
    sheet = ot.Timesheet(base_workbook, "Табель")
    sheet.wb.defined_names["Словник"] = DefinedName("Словник", attr_text="[1]СЛОВНИК!$G$2:$G$998")
    sheet.ws.defined_names["Оклад"] = DefinedName("Оклад", attr_text="_xlfn.XLOOKUP(1,[2]Тарифний!$A$1:$A$9,[2]Тарифний!$D$1:$D$9)")
    output_path = str(tmp_path / "ОБЛІК.xlsx")

    sheet.save(output_path)

    xml = _workbook_xml(output_path)
    assert "[1]" not in xml and "[2]" not in xml
    assert "Словник" not in xml and "Оклад" not in xml


def test_save_keeps_names_without_external_links(base_workbook, tmp_path):
    sheet = ot.Timesheet(base_workbook, "Табель")
    sheet.wb.defined_names["Загальне"] = DefinedName("Загальне", attr_text="Табель!$A$1:$A$9")
    sheet.ws.defined_names["Місцеве"] = DefinedName("Місцеве", attr_text="Табель!$B$1:$B$9")
    output_path = str(tmp_path / "ОБЛІК.xlsx")

    sheet.save(output_path)

    saved = load_workbook(output_path)
    assert "Загальне" in saved.defined_names
    assert "Місцеве" in saved["Табель"].defined_names


def test_export_for_money_project_removes_names_of_external_links(base_workbook, tmp_path):
    wb = load_workbook(base_workbook)
    wb.defined_names["Словник"] = DefinedName("Словник", attr_text="[1]СЛОВНИК!$G$2:$G$998")
    source = str(tmp_path / "джерело.xlsx")
    wb.save(source)
    output_path = str(tmp_path / "ОБЛІК.xlsx")

    ot.export_for_money_project(source, output_path, "ТРАВЕНЬ")

    assert "[1]" not in _workbook_xml(output_path)


def test_save_removes_external_links_before_saving(base_workbook, tmp_path):
    """Timesheet.save() прибирає зовнішні посилання ПЕРЕД self.wb.save() -
    інакше (осиротіле посилання пережило б збереження, як діагностовано на
    реальному resources/ОБЛІК.xlsx) openpyxl впав би з AttributeError,
    намагаючись серіалізувати непридатний запис."""
    sheet = ot.Timesheet(base_workbook, "Табель")
    sheet.wb._external_links = ["осиротіле посилання (заглушка тесту)"]  # pyright: ignore[reportAttributeAccessIssue]
    output_path = tmp_path / "out" / "ОБЛІК.xlsx"

    sheet.save(str(output_path))

    assert load_workbook(str(output_path))._external_links == []  # pyright: ignore[reportAttributeAccessIssue]


def test_save_preserves_workbook_and_writes_to_new_path(base_workbook, tmp_path):
    sheet = ot.Timesheet(base_workbook, "Табель")
    output_path = tmp_path / "out" / "ОБЛІК.xlsx"

    sheet.save(str(output_path))

    assert output_path.exists()
    saved = load_workbook(str(output_path))
    assert saved["Табель"].cell(row=2, column=3).value == "ПЕРШИЙ Перший Перший"


def test_save_wraps_permission_error_with_a_friendly_message(base_workbook, tmp_path, monkeypatch):
    """Реальний випадок: цільовий файл зараз відкритий у Excel -
    self.wb.save() падає з PermissionError і всипає "сирий" traceback
    (WinError 32 і т.п.). Обгортаємо зрозумілим повідомленням українською -
    той самий текст, що бачить користувач (index.py ловить його й друкує без
    traceback), а НЕ сам закриваємо файл (ризик втратити незбережені зміни)."""
    sheet = ot.Timesheet(base_workbook, "Табель")
    output_path = tmp_path / "out" / "ОБЛІК.xlsx"

    def _raise(*args, **kwargs):
        raise PermissionError("[WinError 32] заблоковано іншою програмою")

    monkeypatch.setattr(sheet.wb, "save", _raise)

    with pytest.raises(PermissionError, match="Закрийте його"):
        sheet.save(str(output_path))


def test_export_for_money_project_renames_the_sole_sheet_and_saves_a_separate_copy(base_workbook, tmp_path):
    """Рішення користувача: готує вже згенерований "ОБЛІК для
    виплат" для сусіднього проєкту: перейменовує аркуш на точну назву, яку
    той проєкт шукає ("ТРАВЕНЬ"), і зберігає це як ОКРЕМУ копію - джерело
    (source_path, "Табель") лишається незмінним."""
    output_path = tmp_path / "out" / "ОБЛІК.xlsx"

    ot.export_for_money_project(base_workbook, str(output_path), "ТРАВЕНЬ")

    assert output_path.exists()
    saved = load_workbook(str(output_path))
    assert saved.sheetnames == ["ТРАВЕНЬ"]
    assert saved["ТРАВЕНЬ"].cell(row=2, column=3).value == "ПЕРШИЙ Перший Перший"
    # Джерело - НЕ перейменоване, лишається "Табель".
    assert load_workbook(base_workbook).sheetnames == ["Табель"]


def test_export_for_money_project_removes_external_links_before_saving(base_workbook, tmp_path, monkeypatch):
    """Той самий принцип, що й Timesheet.save вище - зовнішні посилання
    (реальний випадок - resources/ОБЛІК.xlsx) прибираються ПЕРЕД збереженням
    копії для money-проєкту, а не переносяться в неї."""
    real_load_workbook = ot.load_workbook

    def _load_with_fake_external_link(*args, **kwargs):
        wb = real_load_workbook(*args, **kwargs)
        wb._external_links = ["осиротіле посилання (заглушка тесту)"]  # pyright: ignore[reportAttributeAccessIssue]
        return wb

    monkeypatch.setattr(ot, "load_workbook", _load_with_fake_external_link)
    output_path = tmp_path / "out" / "ОБЛІК.xlsx"

    ot.export_for_money_project(base_workbook, str(output_path), "ТРАВЕНЬ")

    assert load_workbook(str(output_path))._external_links == []  # pyright: ignore[reportAttributeAccessIssue]


def test_export_for_money_project_wraps_permission_error_with_a_friendly_message(base_workbook, tmp_path, monkeypatch):
    """Той самий принцип, що й Timesheet.save вище - цільовий файл зайнятий
    іншою програмою дає зрозуміле повідомлення, а не сирий traceback."""
    from openpyxl import Workbook as _Workbook

    output_path = tmp_path / "out" / "ОБЛІК.xlsx"

    def _raise(*args, **kwargs):
        raise PermissionError("[WinError 32] заблоковано іншою програмою")

    monkeypatch.setattr(_Workbook, "save", _raise)

    with pytest.raises(PermissionError, match="спробуйте ще раз"):
        ot.export_for_money_project(base_workbook, str(output_path), "ТРАВЕНЬ")


def _wide_timesheet(tmp_path, pib, values, days=40, first_day=datetime(2026, 8, 1)):
    days = max(days, len(values))
    header = ["ПОСАДА", "ЗВАННЯ", "ПІБ"] + [first_day + timedelta(days=i) for i in range(days)]
    row = ["Посада1", "сержант", pib] + values + [None] * (days - len(values))
    path = _write_workbook(tmp_path / "ОБЛІК.xlsx", header, [row])
    return ot.Timesheet(path, "Табель")


# --- мінімум людей підрозділу на 30 --------------------------------

_NOVEMBER = [datetime(2026, 11, day) for day in range(1, 31)]


def _month_timesheet(tmp_path, rows):
    """ОБЛІК для виплат за листопад 2026 (з базовою колонкою 31.10 - там 100):
    rows - [(підрозділ, ПІБ, значення на кожен день чи одне на весь місяць)]."""
    header = ["ПІДРОЗДІЛ", "ПОСАДА", "ЗВАННЯ", "ПІБ", datetime(2026, 10, 31), *_NOVEMBER]
    body = []
    for number, (pidrozdil, pib, values) in enumerate(rows, start=1):
        days = values if isinstance(values, list) else [values] * len(_NOVEMBER)
        body.append([pidrozdil, f"Посада{number}", "солдат", pib, 100, *days])
    return ot.Timesheet(_write_workbook(tmp_path / "ОБЛІК.xlsx", header, body), "Табель")


def _except_on(day, value, base=30):
    """30 увесь листопад, крім дня day - там value."""
    return [value if number == day else base for number in range(1, 31)]


def test_on_30_means_some_30_and_no_100_70_or_170_in_the_period(tmp_path):
    """Рішення користувача 08.12.2026: на 30 - хоч один день 30 і жодного дня
    100, 70 чи 170 у періоді; інші дні (ВП, ШП, 10, порожньо) не заважають -
    реальний випадок: ВП 1-го числа, далі 30, жодного 100 - на 30. Колонка
    31.10 (базовий день) не враховується, а 30 текстом - не категорія."""
    sheet = _month_timesheet(tmp_path, [
        ("омега", "ПЕРШИЙ Перший Перший", 30),
        ("омега", "ДРУГИЙ Другий Другий", _except_on(15, 100)),
        ("омега", "ТРЕТІЙ Третій Третій", _except_on(30, None)),
        ("омега", "ЧЕТВЕРТИЙ Четвертий Четвертий", "30"),
        ("альфа", "П'ЯТИЙ П'ятий П'ятий", _except_on(1, "ВП")),
        ("альфа", "ШОСТИЙ Шостий Шостий", _except_on(3, 170)),
        ("альфа", "СЬОМИЙ Сьомий Сьомий", _except_on(3, 70)),
        ("альфа", "ВОСЬМИЙ Восьмий Восьмий", "ВП"),
        ("альфа", "ДЕВ'ЯТИЙ Дев'ятий Дев'ятий", _except_on(10, 10)),
    ])

    assert set(ot.people_on_30(sheet, excluded=())) == {
        ot.normalize_name(name) for name in (
            "ПЕРШИЙ Перший Перший", "ТРЕТІЙ Третій Третій", "П'ЯТИЙ П'ятий П'ятий", "ДЕВ'ЯТИЙ Дев'ятий Дев'ятий",
        )
    }


def test_on_30_counts_only_from_the_first_of_the_month_to_the_chosen_date(tmp_path):
    """Рішення користувача: період - з 1-го числа місяця Табеля до дати,
    обраної на старті (тут 08.11), бо місяць ще не минув: 100 після неї не
    заважає; дата після кінця місяця - увесь місяць."""
    sheet = _month_timesheet(tmp_path, [
        ("омега", "ПЕРШИЙ Перший Перший", [30] * 8 + [None] * 22),
        ("омега", "ДРУГИЙ Другий Другий", [30] * 8 + [100] * 22),
        ("омега", "ТРЕТІЙ Третій Третій", [30] * 7 + [100] + [None] * 22),
    ])

    assert set(ot.people_on_30(sheet, excluded=(), until=date(2026, 11, 8))) == {
        ot.normalize_name("ПЕРШИЙ Перший Перший"), ot.normalize_name("ДРУГИЙ Другий Другий"),
    }
    assert set(ot.people_on_30(sheet, excluded=(), until=date(2026, 12, 8))) == {ot.normalize_name("ПЕРШИЙ Перший Перший")}
    assert [day.day for day, _col in ot.on_30_period(sheet, until=date(2026, 11, 8))] == list(range(1, 9))


def test_people_away_without_leave_on_the_chosen_date_are_not_counted(tmp_path):
    """Рішення користувача 28.12.2026: хто в СЗЧ, того на 30 не рахувати, хоч
    30 раніше цього місяця й був; повернувся до обраної дати - рахується."""
    sheet = _month_timesheet(tmp_path, [
        ("омега", "ПЕРШИЙ Перший Перший", [30] * 5 + ["СЗЧ"] * 25),
        ("омега", "ДРУГИЙ Другий Другий", [30] * 2 + ["СЗЧ"] * 2 + [30] * 26),
        ("омега", "ТРЕТІЙ Третій Третій", [30] * 5 + ["СЗЧ"] * 3 + [None] * 22),
    ])

    assert set(ot.people_on_30(sheet, excluded=(), until=date(2026, 11, 8))) == {ot.normalize_name("ДРУГИЙ Другий Другий")}
    assert len(ot.people_on_30(sheet, excluded=(), until=date(2026, 11, 5))) == 3


def test_people_from_the_settings_list_are_not_counted(tmp_path):
    """Рішення користувача: людину зі списку "Не входять у мінімум на 30"
    правило не стосується (регістр і зайві пробіли в ПІБ не важать)."""
    sheet = _month_timesheet(tmp_path, [("омега", "ПЕРШИЙ Перший Перший", 30), ("омега", "ДРУГИЙ Другий Другий", 30)])

    assert list(ot.people_on_30(sheet, excluded=("  перший   ПЕРШИЙ перший ",))) == [
        ot.normalize_name("ДРУГИЙ Другий Другий"),
    ]


def test_subdivision_with_fewer_people_on_30_than_its_minimum_is_reported(tmp_path):
    """Рішення користувача: "6 з 7 очікуваних" - скільки на 30 за періодь і
    скільки має бути. Підрозділ - за колонкою ПІДРОЗДІЛ без урахування
    регістру; без мінімуму чи з мінімумом 0 - не перевіряється."""
    sheet = _month_timesheet(tmp_path, [
        ("омега", "ПЕРШИЙ Перший Перший", 30),
        ("омега", "ДРУГИЙ Другий Другий", 30),
        ("омега", "ТРЕТІЙ Третій Третій", 30),
        ("омега", "ЧЕТВЕРТИЙ Четвертий Четвертий", 100),
        ("1 КАППА", "П'ЯТИЙ П'ятий П'ятий", 30),
    ])
    minimums = {"омега": 3, "1 каппа": 1, "альфа": 0, "гама": 2}

    shortfalls = ot.minimum_on_30_shortfalls(sheet, minimums, excluded=("ТРЕТІЙ Третій Третій",))

    assert shortfalls == [
        {"subdivision": "омега", "count": 2, "minimum": 3},
        {"subdivision": "гама", "count": 0, "minimum": 2},
    ]
    assert ot.minimum_on_30_shortfalls(sheet, minimums, excluded=()) == [
        {"subdivision": "гама", "count": 0, "minimum": 2},
    ]


def test_people_on_30_are_counted_for_every_subdivision(tmp_path):
    """Прохання користувача 31.12.2026: показувати всіх, і тих, хто понад
    мінімум. Задані в "Мінімум на 30" - у своєму порядку (хоч і порожні), решта,
    де хтось на 30, - назвою з Табеля, людина без підрозділу - теж."""
    sheet = _month_timesheet(tmp_path, [
        (" 1  КАППА ", "ПЕРШИЙ Перший Перший", 30),
        ("омега", "ДРУГИЙ Другий Другий", 30),
        ("Омега", "ТРЕТІЙ Третій Третій", 30),
        (None, "ЧЕТВЕРТИЙ Четвертий Четвертий", 30),
        ("дельта", "П'ЯТИЙ П'ятий П'ятий", 100),
    ])

    assert ot.minimum_on_30_counts(sheet, {"гама": 2, "омега": 1}, excluded=()) == [
        {"subdivision": "гама", "count": 0, "minimum": 2},
        {"subdivision": "омега", "count": 2, "minimum": 1},
        {"subdivision": "1 КАППА", "count": 1, "minimum": None},
        {"subdivision": "без підрозділу", "count": 1, "minimum": None},
    ]


def _pib_fill(sheet, row=2):
    return sheet.ws.cell(row=row, column=sheet.label_columns["ПІБ"]).fill


def test_names_of_people_on_30_whole_month_get_the_color_of_30(tmp_path):
    """Рішення користувача: ПІБ тих, хто на 30, - кольором
    статусу 30 з таблиці "Статуси". Решта рядків і клітинок - як були;
    людина зі списку винятків - без кольору."""
    from constants import STATUS_COLORS

    sheet = _month_timesheet(tmp_path, [
        ("омега", "ПЕРШИЙ Перший Перший", 30),
        ("омега", "ДРУГИЙ Другий Другий", 100),
        ("омега", "ТРЕТІЙ Третій Третій", 30),
    ])

    assert ot.highlight_people_on_30(sheet, excluded=("ТРЕТІЙ Третій Третій",)) == 1

    assert _pib_fill(sheet, row=2).start_color.rgb == STATUS_COLORS[30]
    assert _pib_fill(sheet, row=3).fill_type is None and _pib_fill(sheet, row=4).fill_type is None
    assert sheet.ws.cell(row=2, column=sheet.label_columns["ПОСАДА"]).fill.fill_type is None


def test_without_a_color_for_30_names_stay_as_they_are(tmp_path, monkeypatch):
    sheet = _month_timesheet(tmp_path, [("омега", "ПЕРШИЙ Перший Перший", 30)])
    monkeypatch.setattr(ot, "_fill_for_status", lambda status: None)

    assert ot.highlight_people_on_30(sheet, excluded=()) == 1
    assert _pib_fill(sheet).fill_type is None


def test_only_people_on_30_get_a_color_and_nobody_is_yellow(tmp_path):
    """Рішення користувача 08.12.2026: жовтого виділення "не весь місяць на
    службі" більше немає - колір має лише ПІБ людей на 30 (хоч і з днем ВП)."""
    sheet = _month_timesheet(tmp_path, [
        ("омега", "ПЕРШИЙ Перший Перший", 30),
        ("омега", "ДРУГИЙ Другий Другий", [100] * 8 + ["ВП"] * 16 + ["СЗЧ"] * 6),
        ("омега", "ТРЕТІЙ Третій Третій", ["ВП"] + [30] * 29),
        ("омега", "ЧЕТВЕРТИЙ Четвертий Четвертий", "10"),
    ])

    assert ot.highlight_people_on_30(sheet, excluded=()) == 2

    assert [_pib_fill(sheet, row=row).start_color.rgb for row in (2, 4)] == [STATUS_COLORS[30]] * 2
    assert [_pib_fill(sheet, row=row).fill_type for row in (3, 5)] == [None, None]
    assert not hasattr(ot, "highlight_people_not_on_duty_whole_month")


@pytest.mark.parametrize("value", [-1, 2.5, "3", True, None])
def test_minimum_on_30_must_be_a_whole_number_from_0(value, monkeypatch):
    import constants

    monkeypatch.setitem(constants._DATA, "SUBDIVISION_MINIMUM_ON_30", {"омега": value})

    with pytest.raises(ValueError, match='Мінімум на 30.*для "омега"'):
        constants._minimum_on_30()


def test_minimum_on_30_keeps_the_subdivisions_and_may_be_absent(monkeypatch):
    import constants

    monkeypatch.setitem(constants._DATA, "SUBDIVISION_MINIMUM_ON_30", {"омега": 0, " 1 каппа ": 3})
    assert constants._minimum_on_30() == {"омега": 0, "1 каппа": 3}
    monkeypatch.delitem(constants._DATA, "SUBDIVISION_MINIMUM_ON_30")
    assert constants._minimum_on_30() == {}


def test_minimum_on_30_config_exposes_whole_names_not_characters():
    from constants import MINIMUM_ON_30_EXCLUDED_NAMES

    assert isinstance(MINIMUM_ON_30_EXCLUDED_NAMES, tuple)
    assert all(isinstance(name, str) and len(name) > 1 for name in MINIMUM_ON_30_EXCLUDED_NAMES)


def _relative_luminance(argb):
    rgb = [int(argb[i:i + 2], 16) / 255 for i in (2, 4, 6)]
    linear = [c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4 for c in rgb]
    return 0.2126 * linear[0] + 0.7152 * linear[1] + 0.0722 * linear[2]


def test_status_colors_keep_black_text_readable():
    """Колір заливки має давати контраст з ЧОРНИМ текстом не менше 4.5:1 (WCAG AA) -
    інакше значення клітинки (напр. "Загиб") стає практично невидимим."""
    for key, argb in STATUS_COLORS.items():
        contrast = (_relative_luminance(argb) + 0.05) / 0.05
        assert contrast >= 4.5, f"{key!r} {argb} контраст {contrast:.1f}"


def test_core_status_colors_are_visibly_distinct():
    """Статуси з РІЗНИМ значенням (не аліаси) мають відрізнятись на око - мінімальна
    відстань у RGB між будь-якою парою не менше 20."""
    core = [
        DEFAULT_STATUS, "ВП", "ВПСЗ", "ШП", "СЗЧ", "ВД", "РТГр", "ВЛК", "ПРВДБ", "ПРВДВЧ", "ЗВФН",
        "ЛМР", "ВПБП", "БПШП", "Загиб", "Смерть", 10, 30, 70, 100, 170,
    ]
    rgb = {key: STATUS_COLORS[key][2:] for key in core}
    for i, a in enumerate(core):
        for b in core[i + 1:]:
            distance = sum((int(rgb[a][j:j + 2], 16) - int(rgb[b][j:j + 2], 16)) ** 2 for j in (0, 2, 4)) ** 0.5
            assert distance >= 20, f"{a!r} {rgb[a]} та {b!r} {rgb[b]} надто схожі (відстань {distance:.0f})"


def test_normalize_name_ignores_the_apostrophe_but_spelling_differences_are_detectable():
    """Рішення користувача (реальний випадок: в ОБЛІК - з
    апострофом, в інших документах - без, і людину не було зіставлено зовсім,
    тож і розбіжність ніде не показувалась): для зіставлення апостроф (будь-
    яке написання, з пробілом після нього, є він чи немає) - не різниця;
    spelled_differently - є апостроф / немає - різниця, а вид апострофа,
    пробіли й регістр - ні."""
    variants = ["П'ЯТИЙ П'ятий П'ятий", "П’ЯТИЙ П’ятий П’ятий", "ПʼЯТИЙ П' ятий Пʼятий", "ПЯТИЙ Пятий Пятий"]
    assert {ot.normalize_name(name) for name in variants} == {"ПЯТИЙ ПЯТИЙ ПЯТИЙ"}
    assert not ot.spelled_differently("П'ЯТИЙ П'ятий П'ятий", "П’ЯТИЙ  П’ятий п’ятий")
    assert not ot.spelled_differently("П'ЯТИЙ П'ятий П'ятий", "П' ЯТИЙ П'ятий П'ятий")
    assert ot.spelled_differently("П'ЯТИЙ П'ятий П'ятий", "ПЯТИЙ Пятий Пятий")
    assert ot.spelled_differently("Не знайдено в ОБЛІК.xlsx", "ПЯТИЙ Пятий Пятий")
    assert not ot.spelled_differently(None, None)


def test_a_letter_written_with_two_symbols_is_the_same_name():
    """Реальний випадок: у книзі "й" записана двома символами ("и" і знак над
    нею). На вигляд ПІБ те саме, а порівняння вважало його іншим, і звіт
    показував два однакові на вигляд ПІБ як невідповідність."""
    name = "ПЕРШИЙ Перший Їжак"
    two_symbols = unicodedata.normalize("NFD", name)
    assert two_symbols != name

    assert ot.normalize_name(two_symbols) == ot.normalize_name(name)
    assert not ot.spelled_differently(two_symbols, name)


def test_apply_events_matches_a_name_spelled_without_the_apostrophe_and_notes_it(tmp_path):
    """Рапорт пише ПІБ без апострофа, ростер - з ним: статус застосовано тій
    самій людині, а в перевірці - що написання різне."""
    path = _write_workbook(tmp_path / "ОБЛІК.xlsx", _HEADER, [
        ["Посада1", "сержант", "П'ЯТИЙ П'ятий П'ятий", "РВЗ", None, None, None, ""],
    ])
    sheet = ot.Timesheet(path, "Табель")
    events = [{"pib_raw": "ПЯТИЙ Пятий Пятий", "status": "ВП", "effective_date": date(2026, 8, 1)}]

    unresolved = ot.apply_events(sheet, events, report_dates=[date(2026, 8, 1)])

    assert sheet.ws.cell(row=2, column=5).value == "ВП"
    assert [item["reason"] for item in unresolved] == [
        "ПІБ \"ПЯТИЙ Пятий Пятий\" з рапорту написано інакше, ніж у роcтері \"П'ЯТИЙ П'ятий П'ятий\" "
        "(апостроф) - статус застосовано; перевірте, яке написання правильне."
    ]


# --- колонка "Завдання яке виконує військовослужбовець" (ОБЛІК для виплат) ---------

_TASKS = {ot.normalize_name("ПЕРШИЙ Перший Перший"): {"actual": "Чергування на точці", "documents": "Оборона"}}


def test_task_column_goes_right_after_pib_and_the_dates_move_with_the_rest(base_workbook, tmp_path):
    """Рішення користувача: одразу після ПІБ - що людина фактично виконує
    (колонка "Завдання яке виконує військовослужбовець" аркуша БЧС). Людини
    немає у файлах БЧС - клітинка порожня. Табель після вставки працює так
    само, а збережений файл читається як і раніше."""
    sheet = ot.Timesheet(base_workbook, "Табель")
    dates = [day for _col, day in sheet.date_columns]

    assert ot.fill_task_column(sheet, _TASKS) == 1

    ws = sheet.ws
    assert [ws.cell(row=1, column=col).value for col in range(1, 6)] == [
        "ПОСАДА", "ЗВАННЯ", "ПІБ", TASK_COLUMN_NAME, datetime(2026, 7, 31),
    ]
    assert [ws.cell(row=row, column=4).value for row in (2, 3)] == ["Чергування на точці", None]
    assert sheet.date_columns == list(zip(range(5, 9), dates))
    assert sheet.label_columns == {"ПОСАДА": 1, "ЗВАННЯ": 2, "ПІБ": 3}
    assert ws.cell(row=2, column=5).value == "РВЗ" and ws.cell(row=3, column=9).value == "якась підстава"
    output = str(tmp_path / "output.xlsx")
    sheet.save(output)
    reread = ot.Timesheet(output, "Табель")
    assert [day for _col, day in reread.date_columns] == dates and reread.label_columns["ПІБ"] == 3


def test_without_tasks_from_the_bchs_files_the_timesheet_stays_as_it_was(base_workbook):
    """Файлів БЧС з колонкою завдань немає (чи в ній порожньо) - нової колонки
    теж немає."""
    sheet = ot.Timesheet(base_workbook, "Табель")
    only_documents = {ot.normalize_name("ПЕРШИЙ Перший Перший"): {"actual": None, "documents": "Оборона"}}

    assert ot.fill_task_column(sheet, {}) == 0
    assert ot.fill_task_column(sheet, only_documents) == 0

    assert sheet.ws.cell(row=1, column=4).value == datetime(2026, 7, 31)


def test_task_column_already_in_the_oblik_is_refreshed_not_added_again(tmp_path):
    """resources/ОБЛІК.xlsx - минулий ОБЛІК для виплат, де колонка вже є:
    завдання оновлюються там, де вона стоїть."""
    path = _write_workbook(tmp_path / "ОБЛІК.xlsx", ["ПІБ", "завдання  яке виконує ВІЙСЬКОВОСЛУЖБОВЕЦЬ", datetime(2026, 8, 1)], [
        ["ПЕРШИЙ Перший Перший", "минулий місяць", "РВЗ"],
        ["ДРУГИЙ Другий Другий", "минулий місяць", "РВЗ"],
    ])
    sheet = ot.Timesheet(path, "Табель")

    assert ot.fill_task_column(sheet, _TASKS) == 1

    assert sheet.ws.max_column == 3
    assert [sheet.ws.cell(row=row, column=2).value for row in (2, 3)] == ["Чергування на точці", None]


def test_inserted_column_takes_along_widths_merges_rules_filter_and_links(tmp_path):
    """openpyxl, вставляючи колонку, зсуває лише клітинки - решту зсуває
    Timesheet.insert_column. Як у реальному resources/ОБЛІК.xlsx: ширина -
    запис на кілька колонок і запис "до кінця аркуша" (зсунутий за останню
    колонку Excel, він робив би файл пошкодженим), автофільтр на всю таблицю."""
    path = _write_workbook(tmp_path / "ОБЛІК.xlsx", _HEADER, [
        ["Посада1", "сержант", "ПЕРШИЙ Перший Перший", "РВЗ", None, None, None, "підстава"],
    ])
    wb = load_workbook(path)
    ws = wb["Табель"]
    ws.column_dimensions["C"].width = 31
    group = ws.column_dimensions["D"]
    group.min, group.max, group.width = 4, 7, 4.6
    rest = ws.column_dimensions["I"]
    rest.min, rest.max, rest.width = 9, 16384, 9
    ws.merge_cells("H3:I3")
    for cells in ("C1:C10", "E2:G2"):
        ws.conditional_formatting.add(cells, CellIsRule(operator="equal", formula=['"ВП"'], fill=PatternFill("solid", start_color="FF0000")))
    validation = DataValidation(type="list", formula1='"РВЗ,ВП"')
    ws.add_data_validation(validation)
    validation.add("D2:G10")
    ws.auto_filter.ref = "A1:H2"
    ws.auto_filter.add_filter_column(4, ["РВЗ"])
    ws["H2"].hyperlink = Hyperlink(ref="H2", location="'Табель'!A1")
    wb.save(path)
    sheet = ot.Timesheet(path, "Табель")

    sheet.insert_column(4)

    output = str(tmp_path / "output.xlsx")
    sheet.wb.save(output)
    ws = load_workbook(output)["Табель"]
    widths = {key: (dimension.min, dimension.max, dimension.width) for key, dimension in ws.column_dimensions.items()}
    assert widths["C"] == (3, 3, 31) and widths["E"] == (5, 8, 4.6) and widths["J"] == (10, 16384, 9)
    assert [str(cells) for cells in ws.merged_cells.ranges] == ["I3:J3"]
    assert sorted(str(rules.sqref) for rules in ws.conditional_formatting) == ["C1:C10", "F2:H2"]
    assert [str(rule.sqref) for rule in ws.data_validations.dataValidation] == ["E2:H10"]
    assert ws.auto_filter.ref == "A1:I2" and [column.colId for column in ws.auto_filter.filterColumn] == [5]
    assert ws["I2"].value == "підстава" and ws["I2"].hyperlink.location == "'Табель'!A1"
    assert sheet.date_columns[0] == (5, date(2026, 7, 31))


@pytest.mark.parametrize("value, expected", [
    ("НеВип", (None, True)), ("невип", (None, True)), ("ППД НеВип", ("ППД", True)), ("ППД", ("ППД", False)),
    (None, (None, False)), (10, (10, False)), ("", ("", False)),
])
def test_split_not_paid(value, expected):
    assert ot.split_not_paid(value) == expected


def _not_paid_sheet(tmp_path, *values):
    """Табель однієї людини за 31.07-05.08 зі значеннями values."""
    days = [datetime(2026, 7, 31), *(datetime(2026, 8, day) for day in range(1, 6))]
    path = _write_workbook(tmp_path / "ОБЛІК.xlsx", ["ПОСАДА", "ЗВАННЯ", "ПІБ", *days], [
        ["Посада1", "сержант", "ПЕРШИЙ Перший Перший", *values]])
    return ot.Timesheet(path, "Табель")


def _event(day, status):
    return {"pib_raw": "ПЕРШИЙ Перший Перший", "effective_date": date(2026, 8, day), "status": status}


def _cells(sheet):
    return [sheet.ws.cell(row=2, column=col).value for col, _day in sheet.date_columns]


@pytest.mark.parametrize("values, events, last_report, presence, paid_as", [
    # "НеВип" - не статус: людина за рапортом у ППД, а позначка - до наступної події.
    (["РВЗ", None, "НеВип"], [(2, "ППД"), (4, "ВП")], 5,
     ["РВЗ", "РВЗ", "ППД", "ППД", "ВП", "ВП"], ["РВЗ", "РВЗ", "НеВип", "НеВип", "ВП", "ВП"]),
    # "ППД НеВип": вписаний статус не губиться й переноситься, як будь-який вписаний.
    (["ВПСЗ", None, "ППД НеВип"], [], 4,
     ["ВПСЗ", "ВПСЗ", "ППД", "ППД", "ППД", None], ["ВПСЗ", "ВПСЗ", "НеВип", "НеВип", "НеВип", None]),
    # Уже в першій колонці.
    (["ППД НеВип"], [(3, "ВП")], 4,
     ["ППД", "ППД", "ППД", "ВП", "ВП", None], ["НеВип", "НеВип", "НеВип", "ВП", "ВП", None]),
    # Після останнього рапорту статусу немає, а позначка вписаного тримається.
    (["РВЗ", None, None, None, "НеВип"], [], 2,
     ["РВЗ", "РВЗ", "РВЗ", None, None, None], ["РВЗ", "РВЗ", "РВЗ", None, "НеВип", "НеВип"]),
])
def test_not_paid_mark_keeps_the_presence_status(tmp_path, values, events, last_report, presence, paid_as):
    sheet = _not_paid_sheet(tmp_path, *values)

    ot.apply_events(sheet, [_event(*event) for event in events],
                    [date(2026, 8, day) for day in range(1, last_report + 1)])

    assert _cells(sheet) == presence
    ot.mark_not_paid(sheet)
    assert _cells(sheet) == paid_as
