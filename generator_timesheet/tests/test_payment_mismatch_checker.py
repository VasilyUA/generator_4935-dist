from datetime import date, datetime

import pytest
import xlwt
from openpyxl import Workbook, load_workbook

import content.information_unit_reader as iur
import content.payment_mismatch_checker as pmc
from content.oblik_timesheet import Timesheet, normalize_name
from content.unit_check_sheet import MESSAGE_TITLE
from constants import DEFAULT_STATUS

_XLS_DATE_STYLE = xlwt.easyxf(num_format_str="DD.MM.YYYY")


def _write_roster(path, rows, header=None):
    wb = Workbook()
    ws = wb.worksheets[0]
    ws.title = "Табель"
    header = header or ["ПОСАДА", "ЗВАННЯ", "ПІБ", datetime(2026, 7, 31), datetime(2026, 8, 1), datetime(2026, 8, 2)]
    for col_idx, value in enumerate(header, start=1):
        ws.cell(row=1, column=col_idx, value=value)
    for row_idx, row_values in enumerate(rows, start=2):
        for col_idx, value in enumerate(row_values, start=1):
            ws.cell(row=row_idx, column=col_idx, value=value)
    wb.save(str(path))
    return str(path)


@pytest.fixture
def roster(tmp_path):
    path = _write_roster(tmp_path / "ОБЛІК.xlsx", [
        ["Посада1", "сержант", "ПЕРШИЙ Перший Перший", "РВЗ", "РВЗ", "РВЗ"],
        ["Посада2", "матрос", "ДРУГИЙ Другий Другий", "ВП", "РВЗ", "РВЗ"],
    ])
    return Timesheet(path, "Табель")


@pytest.fixture
def roster_with_pidrozdil(tmp_path):
    path = _write_roster(
        tmp_path / "ОБЛІК.xlsx",
        [["підрозділ 1", "Посада1", "сержант", "ПЕРШИЙ Перший Перший", "РВЗ", "РВЗ", "РВЗ"]],
        header=["ПІДРОЗДІЛ", "ПОСАДА", "ЗВАННЯ", "ПІБ", datetime(2026, 7, 31), datetime(2026, 8, 1), datetime(2026, 8, 2)],
    )
    return Timesheet(path, "Табель")


def _find_mismatches(timesheet, snapshot):
    """pmc.find_mismatches без записів "немає в жодному файлі information_unit"
    - у фікстурах ростера є люди, яких snapshot навмисно не згадує; ці записи
    перевіряють окремі тести (test_find_mismatches_reports_a_roster_person_
    absent_from_every_file та сусідні)."""
    return [record for record in pmc.find_mismatches(timesheet, snapshot) if record["file_name"] != pmc._NOT_IN_FILES_LABEL]


def test_find_mismatches_reports_a_roster_person_absent_from_every_file(roster):
    """Реальний випадок, підтверджений користувачем: людина є в ОБЛІК, але
    жоден файл information_unit її не подає, і вона не "БЗ" - розбіжність;
    дати - ті, що подають файли, файлова сторона - напис."""
    snapshot = {
        (normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 8, 1)): [
            ("файл1.xlsx", "ПЕРШИЙ Перший Перший", None, "Посада1", "сержант", "РВЗ"),
        ],
    }

    records = pmc.find_mismatches(roster, snapshot)

    assert [(r["file_name"], r["roster_pib_raw"], r["file_pib_raw"], r["file_zvannya"], r["dates"]) for r in records] == [
        (pmc._NOT_IN_FILES_LABEL, "ДРУГИЙ Другий Другий", pmc._NOT_IN_FILES_LABEL, pmc._NOT_IN_FILES_LABEL,
         {date(2026, 8, 1): ("РВЗ", None)}),
    ]


@pytest.mark.parametrize("last_status", ["БЗ", "полон", "Інт", "ПРВДБ", "ПРВДВЧ", "ПРВД", "Загиб", "СЗЧ"])
def test_find_mismatches_does_not_report_absent_people_who_are_no_longer_on_the_unit_books(roster, last_status):
    """Безвісті (рішення користувача) і так само переведені,
    загиблі, СЗЧ - підрозділ їх і не має подавати."""
    roster.ws.cell(row=3, column=6).value = last_status  # ДРУГИЙ, 02.08 - останній статус
    snapshot = {
        (normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 8, 1)): [
            ("файл1.xlsx", "ПЕРШИЙ Перший Перший", None, "Посада1", "сержант", "РВЗ"),
        ],
    }

    assert pmc.find_mismatches(roster, snapshot) == []


def test_find_mismatches_does_not_report_absent_people_listed_in_data_json(roster, monkeypatch):
    """Рішення користувача: людина зі списку винятків
    resources/data.json (довготривале лікування) не дає запису "немає в
    жодному файлі"; ПІБ порівнюється без регістру й зайвих пробілів."""
    monkeypatch.setattr(pmc, "PAYMENT_ABSENT_FROM_FILES_EXCLUDE_NAMES", ("ДРУГИЙ  другий Другий",))
    snapshot = {
        (normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 8, 1)): [
            ("файл1.xlsx", "ПЕРШИЙ Перший Перший", None, "Посада1", "сержант", "РВЗ"),
        ],
    }

    assert pmc.find_mismatches(roster, snapshot) == []


def test_find_mismatches_does_not_double_report_a_differently_spelled_person(roster):
    """Файл подає людину з іншим по-батькові - вона вже показана як "не
    знайдено в ОБЛІК" з кандидатом; окремого запису "немає в жодному файлі"
    для того самого кандидата немає. Порожня тека information_unit - нічого."""
    snapshot = {
        (normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 8, 1)): [
            ("файл1.xlsx", "ПЕРШИЙ Перший Перший", None, "Посада1", "сержант", "РВЗ"),
        ],
        (normalize_name("ДРУГИЙ Другий Інший"), date(2026, 8, 1)): [
            ("файл1.xlsx", "ДРУГИЙ Другий Інший", None, "Посада2", "матрос", "РВЗ"),
        ],
    }

    records = pmc.find_mismatches(roster, snapshot)

    assert [r["file_name"] for r in records] == ["файл1.xlsx"]
    assert records[0]["roster_pib_raw"] == "ДРУГИЙ Другий Другий"
    assert pmc.find_mismatches(roster, {}) == []


# -------------------------
# _read_tabel_snapshot / _read_bchs_snapshot - порожні клітинки
# -------------------------
def test_read_tabel_snapshot_skips_empty_day_cells(tmp_path):
    """Порожня клітинка дня на аркуші ТАБЕЛЬ не потрапляє в знімок - лише заповнені."""
    wb = Workbook()
    ws = wb.worksheets[0]
    ws.title = "табель"
    ws.cell(row=1, column=1, value="ПІБ")
    ws.cell(row=1, column=2, value=datetime(2026, 8, 1))
    ws.cell(row=1, column=3, value=datetime(2026, 8, 2))
    ws.cell(row=2, column=1, value="ПЕРШИЙ Перший Перший")
    ws.cell(row=2, column=2, value="ВП")  # 01.08 заповнена, 02.08 - порожня

    snapshot = {}
    reason = iur._read_tabel_sheet(wb, str(tmp_path / "табель.xlsx"), snapshot)

    assert reason is None
    assert len(snapshot) == 1
    assert {key[0] for key in snapshot} == {normalize_name("ПЕРШИЙ Перший Перший")}


def test_read_bchs_snapshot_skips_default_status_row_without_payment(tmp_path):
    """Рядок БЧС зі статусом за замовчуванням (РВЗ) і порожньою виплатою не додає нічого."""
    path = tmp_path / "БЧС Підрозділ1 01.08.2026.xlsx"
    wb = Workbook()
    ws = wb.worksheets[0]
    ws.title = "БЧС"
    ws.cell(row=1, column=1, value="Підрозділ")
    for col_idx, text in enumerate(["Посада", "Звання", "ПРІЗВИЩЕ ім'я по батькові", "БЧС", "Виплата додактової винагороди"], start=1):
        ws.cell(row=2, column=col_idx, value=text)
    for col_idx, value in enumerate(["Посада1", "сержант", "ПЕРШИЙ Перший Перший", DEFAULT_STATUS, None], start=1):
        ws.cell(row=3, column=col_idx, value=value)
    wb.save(str(path))

    snapshot = {}
    reason = iur._read_bchs_sheet(load_workbook(str(path)), str(path), snapshot)

    assert reason is None
    assert snapshot == {}


# -------------------------
# find_mismatches
# -------------------------

def _single_person_mismatches(tmp_path, final_value, file_value):
    path = _write_roster(tmp_path / "ОБЛІК.xlsx", [
        ["Посада1", "сержант", "ПЕРШИЙ Перший Перший", final_value, final_value, final_value],
    ])
    snapshot = {(normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 8, 1)): [
        ("файл1.xlsx", "ПЕРШИЙ Перший Перший", None, "Посада1", "сержант", file_value),
    ]}
    return _find_mismatches(Timesheet(path, "Табель"), snapshot)


@pytest.mark.parametrize("final_value", ["ВПСЗ", "ШП", "100_ВПБП", "100_БПШП"])
def test_find_mismatches_treatment_or_health_leave_against_rozp_in_the_file_is_not_a_mismatch(tmp_path, final_value):
    """Рішення користувача: в ОБЛІК лікування чи відпустка за станом здоров'я
    (ВПБП/БПШП - у формі ОБЛІК для виплат), а файл БЧС подає "Розп" - не
    розбіжність. Реальний випадок: 100_БПШП проти "Розп" 15 днів."""
    assert _single_person_mismatches(tmp_path, final_value, "Розп") == []


@pytest.mark.parametrize("file_value", ["ВПСЗ", "ВПБП", "ШП", "БПШП"])
def test_find_mismatches_rozp_against_treatment_in_the_file_is_a_mismatch(tmp_path, file_value):
    """Рішення користувача: навпаки - "Розп" в ОБЛІК, а файл подає лікування чи
    відпустку за станом здоров'я - розбіжність, і командиру - "має бути (Розп)"."""
    records = _single_person_mismatches(tmp_path, "Розп", file_value)

    assert [r["dates"] for r in records] == [{date(2026, 8, 1): ("Розп", file_value)}]
    assert pmc._message_entry(records[0])[2] == ["01.08.2026 статус має бути (Розп)"]


def test_find_mismatches_rozp_against_a_payment_category_is_still_not_compared(tmp_path):
    """"Розп" в ОБЛІК, як і раніше, з іншими значеннями файлу не порівнюється."""
    assert _single_person_mismatches(tmp_path, "Розп", 100) == []


def test_find_mismatches_skips_when_file_reports_same_default_status(roster):
    snapshot = {
        (normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 8, 1)): [
            ("файл1.xlsx", "ПЕРШИЙ Перший Перший", None, "Посада1", "сержант", "РВЗ"),
        ],
    }

    assert _find_mismatches(roster, snapshot) == []


def test_find_mismatches_detects_numeric_value_mismatch(roster):
    snapshot = {
        (normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 8, 1)): [
            ("файл1.xlsx", "ПЕРШИЙ Перший Перший", None, "Посада1", "сержант", 100),
        ],
    }

    records = _find_mismatches(roster, snapshot)

    assert len(records) == 1
    assert records[0]["file_name"] == "файл1.xlsx"
    assert records[0]["roster_pib_raw"] == "ПЕРШИЙ Перший Перший"
    assert records[0]["file_pib_raw"] == "ПЕРШИЙ Перший Перший"
    assert records[0]["dates"] == {date(2026, 8, 1): ("РВЗ", 100)}


def test_find_mismatches_detects_non_default_status_text_mismatch(roster):
    """Реальний випадок: аркуш БЧС каже "ВД" замість числа - теж розбіжність,
    так само як число, що не збігається."""
    snapshot = {
        (normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 8, 1)): [
            ("файл1.xlsx", "ПЕРШИЙ Перший Перший", None, "Посада1", "сержант", "ВД"),
        ],
    }

    records = _find_mismatches(roster, snapshot)

    assert records[0]["dates"] == {date(2026, 8, 1): ("РВЗ", "ВД")}


def test_find_mismatches_detects_mismatch_when_final_status_is_a_resolved_number(roster):
    """Реальний випадок: роcтер уже застосував категорію виплати (число, не
    "РВЗ" - apply_payment_values спрацював), а ЦЕЙ САМИЙ чи ІНШИЙ файл
    information_unit подає ІНШЕ число для тієї ж дати - це РЕАЛЬНА
    розбіжність (підрозділи не погоджуються між собою), незалежно від того,
    що фінальний статус давно не буквально "РВЗ" - порівняння НЕ обмежується
    лише текстовим статусом "РВЗ", а й уже застосованими числами."""
    snapshot = {
        (normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 8, 1)): [
            ("файл1.xlsx", "ПЕРШИЙ Перший Перший", None, "Посада1", "сержант", 200),
        ],
    }
    roster.ws.cell(row=2, column=5).value = 100  # 01.08 - вже застосована категорія 100 (не "РВЗ")

    records = _find_mismatches(roster, snapshot)

    assert len(records) == 1
    assert records[0]["dates"] == {date(2026, 8, 1): (100, 200)}


def test_find_mismatches_ignores_dates_with_a_non_comparable_status(roster):
    """Реальний випадок: людина в СЗЧ - подальше звітування підрозділу про
    категорію виплати НЕ суперечить цьому статусу (людина або й далі
    отримує виплату на загальних підставах, або дані підрозділу вже
    застаріли) - не повинно породжувати запис у звіті розбіжностей,
    незалежно від того, що каже файл information_unit для цієї дати.
    "ВП"/"ВЛК"/"ВПЗС"/"ВПСЗ"/"ШП"/"Аршт" тут НЕ перевіряються - вони, на
    відміну від СЗЧ, ТЕПЕР у PAYMENT_MISMATCH_COMPARABLE_STATUSES (див.
    тести нижче)."""
    roster.ws.cell(row=2, column=5).value = "СЗЧ"  # 01.08
    snapshot = {
        (normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 8, 1)): [
            ("файл1.xlsx", "ПЕРШИЙ Перший Перший", None, "Посада1", "сержант", 100),
        ],
    }

    assert _find_mismatches(roster, snapshot) == []


def test_find_mismatches_detects_szch_reported_for_a_newly_arrived_person(roster):
    """Реальний випадок, підтверджений користувачем: в ОБЛІК "НОВ", а
    командир у файлі БЧС подає "СЗЧ" - МАЄ потрапити в
    error_mis_statuses.xlsx (раніше "НОВ" не був порівнюваним статусом і
    такі дати мовчки пропускались)."""
    roster.ws.cell(row=2, column=5).value = "НОВ"  # 01.08
    snapshot = {
        (normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 8, 1)): [
            ("файл1.xlsx", "ПЕРШИЙ Перший Перший", None, "Посада1", "сержант", "СЗЧ"),
        ],
    }

    records = _find_mismatches(roster, snapshot)

    assert len(records) == 1
    assert records[0]["dates"] == {date(2026, 8, 1): ("НОВ", "СЗЧ")}


@pytest.mark.parametrize("newcomer_status", ["Адап", "БЗВП"])
def test_find_mismatches_detects_100_reported_for_a_person_still_on_adaptation_in_oblik(roster, newcomer_status):
    """Реальний випадок, підтверджений користувачем: в ОБЛІК "Адап" (лише
    початкове значення, жоден рапорт його не змінив), а підрозділ уже подає
    100 - МАЄ потрапити в error_mis_statuses.xlsx; уся група новоприбулих
    (НОВ = Адап = БЗВП). 10 чи той самий статус від підрозділу - ні."""
    roster.ws.cell(row=2, column=5).value = newcomer_status  # 01.08
    roster.ws.cell(row=2, column=6).value = newcomer_status  # 02.08
    person = normalize_name("ПЕРШИЙ Перший Перший")
    for file_values, expected_red in (((10, newcomer_status), {}), ((10, 100), {date(2026, 8, 2): (newcomer_status, 100)})):
        snapshot = {
            (person, date(2026, 8, day)): [("файл1.xlsx", "ПЕРШИЙ Перший Перший", None, "Посада1", "сержант", value)]
            for day, value in zip((1, 2), file_values)
        }

        records = _find_mismatches(roster, snapshot)

        red = {d: pair for record in records for d, pair in record["dates"].items()
               if not pmc._statuses_equivalent(pair[1], pair[0])}
        assert red == expected_red


@pytest.mark.parametrize("oblik_status, written", [("Адап", 10), ("НОВ", 10), ("БЗВП", 10), ("РРез", "РРез"), ("Ррез", "Ррез")])
@pytest.mark.parametrize("category", [100, 30])
def test_newcomer_or_reserve_against_a_regular_category_reaches_the_report(tmp_path, oblik_status, written, category):
    """Рішення користувача 28.11.2026, реальні випадки: "Адап"/"НОВ" увесь
    місяць у Табелі, а підрозділ подає 100/30; "Ррез" - 100. Увесь шлях:
    apply_payment_values, потім find_mismatches. Колись ОБЛІК для виплат
    мовчки брав категорію підрозділу (рядки "Адап | 100 | 100" ... у
    "Заміни для виплат"), і порівнювати вже не було з чим - у
    error_mis_statuses.xlsx нічого не з'являлось."""
    from content.oblik_timesheet import apply_payment_values

    path = _write_roster(tmp_path / "ОБЛІК.xlsx", [
        ["Посада1", "сержант", "ПЕРШИЙ Перший Перший", oblik_status, oblik_status, oblik_status],
    ])
    timesheet = Timesheet(path, "Табель")
    key = (normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 8, 1))
    apply_payment_values(timesheet, {key: [category]})

    records = _find_mismatches(timesheet, {key: [("файл1.xlsx", "ПЕРШИЙ Перший Перший", None, "Посада1", "сержант", category)]})

    assert [record["dates"] for record in records] == [{date(2026, 8, 1): (written, category)}]


def test_find_mismatches_detects_ppd_reported_for_a_person_on_training(roster):
    """Реальний випадок, підтверджений користувачем: в ОБЛІК "Навч", а
    підрозділ у файлі БЧС подає "ППД" - МАЄ потрапити в
    error_mis_statuses.xlsx (раніше "Навч" не був порівнюваним статусом);
    той самий "Навч" у файлі - не розбіжність."""
    roster.ws.cell(row=2, column=5).value = "Навч"  # 01.08
    roster.ws.cell(row=2, column=6).value = "Навч"  # 02.08
    person = normalize_name("ПЕРШИЙ Перший Перший")
    snapshot = {
        (person, date(2026, 8, 1)): [("файл1.xlsx", "ПЕРШИЙ Перший Перший", None, "Посада1", "сержант", "ППД")],
        (person, date(2026, 8, 2)): [("файл2.xlsx", "ПЕРШИЙ Перший Перший", None, "Посада1", "сержант", "навч")],
    }

    records = _find_mismatches(roster, snapshot)

    assert [(r["file_name"], r["dates"]) for r in records] == [("файл1.xlsx", {date(2026, 8, 1): ("Навч", "ППД")})]


def test_find_mismatches_reports_a_missing_position_and_a_different_rank_even_when_statuses_match(roster):
    """Реальний випадок, підтверджений користувачем: статуси у файлі БЧС уже
    збігаються з ОБЛІК, але посада порожня, а звання інше - людина МАЄ бути
    в error_mis_statuses.xlsx. Людина з тими самими посадою/званням - ні."""
    snapshot = {
        (normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 8, 1)): [
            ("файл1.xlsx", "ПЕРШИЙ Перший Перший", None, None, "матрос", "РВЗ"),
        ],
        (normalize_name("ДРУГИЙ Другий Другий"), date(2026, 8, 1)): [
            ("файл1.xlsx", "ДРУГИЙ Другий Другий", None, "Посада2", "матрос", "РВЗ"),
        ],
    }

    records = _find_mismatches(roster, snapshot)

    assert [(r["roster_pib_raw"], r["file_posada"], r["file_zvannya"]) for r in records] == [
        ("ПЕРШИЙ Перший Перший", None, "матрос"),
    ]
    assert records[0]["dates"] == {date(2026, 8, 1): ("РВЗ", "РВЗ")}


def test_find_mismatches_ignores_positions_of_a_file_without_a_position_column(roster):
    """Файл, де посада порожня в УСІХ людей (колонки немає) - не причина
    вносити кожну людину цього файлу у звіт."""
    snapshot = {
        (normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 8, 1)): [
            ("файл1.xlsx", "ПЕРШИЙ Перший Перший", None, None, "сержант", "РВЗ"),
        ],
        (normalize_name("ДРУГИЙ Другий Другий"), date(2026, 8, 1)): [
            ("файл1.xlsx", "ДРУГИЙ Другий Другий", None, None, "матрос", "РВЗ"),
        ],
    }

    assert _find_mismatches(roster, snapshot) == []


def test_find_mismatches_does_not_report_a_differently_written_subdivision_alone(roster_with_pidrozdil):
    """Підрозділи пишуть ту саму назву по-різному - сама відмінність
    ПІДРОЗДІЛУ (не в PAYMENT_MISMATCH_LABEL_COLUMNS) людину у звіт не вносить."""
    snapshot = {
        (normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 8, 1)): [
            ("файл1.xlsx", "ПЕРШИЙ Перший Перший", "підрозділ 1 (інакше)", "Посада1", "сержант", "РВЗ"),
        ],
    }

    assert _find_mismatches(roster_with_pidrozdil, snapshot) == []


@pytest.mark.parametrize("information_unit_value", ["НОВ", "БЗВП", 10])
def test_find_mismatches_accepts_identical_values_for_a_newly_arrived_person(roster, information_unit_value):
    """"НОВ" і "БЗВП" - за рішенням користувача ідентичні (обидва -
    категорія 10), тож це не розбіжність."""
    roster.ws.cell(row=2, column=5).value = "НОВ"  # 01.08
    snapshot = {
        (normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 8, 1)): [
            ("файл1.xlsx", "ПЕРШИЙ Перший Перший", None, "Посада1", "сержант", information_unit_value),
        ],
    }

    assert _find_mismatches(roster, snapshot) == []


@pytest.mark.parametrize("status", ["ВЛК", "ВП", "ВПЗС", "ВПСЗ", "ШП"])
def test_find_mismatches_detects_disagreement_on_vlk_or_vp(roster, status):
    """Реальні випадки: щоденний рапорт показує "ВЛК" і, наступного дня,
    "ВП" (типова послідовність "виписаний... ВЛК... потребує відпустки..."),
    чи "ВПЗС" (окремий статус, НЕ те саме, що "ВПСЗ"), чи "ВПСЗ" (вибуття у
    відпустку за станом здоров'я), чи "ШП" (день госпіталізації, коли
    PAYMENT_STATUS_OVERRIDES["ШП"] НЕ спрацював, бо information_unit подав
    НЕ "БПШП" - просто число), а файл information_unit ОДНОСТАЙНО й далі
    каже число (категорія виплати) для ТИХ САМИХ дат - підозріла
    суперечність, варта ручної перевірки, тож "ВЛК"/"ВП"/"ВПЗС"/"ВПСЗ"/"ШП"
    (на відміну від СЗЧ вище) - у PAYMENT_MISMATCH_COMPARABLE_STATUSES
    (constants.py)."""
    roster.ws.cell(row=2, column=5).value = status  # 01.08
    snapshot = {
        (normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 8, 1)): [
            ("файл1.xlsx", "ПЕРШИЙ Перший Перший", None, "Посада1", "сержант", 100),
        ],
    }

    records = _find_mismatches(roster, snapshot)

    assert len(records) == 1
    assert records[0]["dates"] == {date(2026, 8, 1): (status, 100)}


def test_find_mismatches_detects_disagreement_on_arrest(roster):
    """Реальний випадок, підтверджений користувачем ("дуже великий баг"):
    людина "Аршт" (арешт за рішенням суду) в ОБЛІК для виплат, а файл
    information_unit ОДНОСТАЙНО й далі подає ЗВИЧАЙНУ категорію виплати
    (число, напр. 30) для ТІЄЇ САМОЇ дати - людина не може одночасно бути
    під арештом і виконувати звичайні завдання, тож це МАЄ бути розбіжність,
    варта ручної перевірки (раніше "Аршт" мовчки не порівнювався взагалі,
    як СЗЧ вище - тепер, на відміну від СЗЧ, "Аршт" теж у PAYMENT_MISMATCH_
    COMPARABLE_STATUSES, constants.py)."""
    roster.ws.cell(row=2, column=5).value = "Аршт"  # 01.08
    snapshot = {
        (normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 8, 1)): [
            ("файл1.xlsx", "ПЕРШИЙ Перший Перший", None, "Посада1", "сержант", 30),
        ],
    }

    records = _find_mismatches(roster, snapshot)

    assert len(records) == 1
    assert records[0]["dates"] == {date(2026, 8, 1): ("Аршт", 30)}


@pytest.mark.parametrize("roster_status", ["БЗ", "полон", "Інт", "100_БПШП", "100_ВПБП"])
def test_find_mismatches_detects_disagreement_on_converted_payment_text(roster, roster_status):
    """Реальний випадок: "БЗ" вручну вписано в resources/ОБЛІК.xlsx (не з
    рапорту), а файл information_unit подає ЩОСЬ ІНШЕ (напр. число - людина
    насправді НЕ "БЗ") - підозріла суперечність, тож "БЗ"/"полон"/"Інт" (в ОБЛІК
    для виплат - окремі статуси, рішення користувача) і "100_БПШП"/"100_ВПБП"
    (конвертовані "БПШП"/"ВПБП") - у PAYMENT_MISMATCH_COMPARABLE_STATUSES."""
    roster.ws.cell(row=2, column=5).value = roster_status  # 01.08
    snapshot = {
        (normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 8, 1)): [
            ("файл1.xlsx", "ПЕРШИЙ Перший Перший", None, "Посада1", "сержант", 30),
        ],
    }

    records = _find_mismatches(roster, snapshot)

    assert len(records) == 1
    assert records[0]["dates"] == {date(2026, 8, 1): (roster_status, 30)}


@pytest.mark.parametrize("roster_status, information_unit_status", [
    ("100_БПШП", "БПШП"), ("100_ВПБП", "ВПБП"),
])
def test_find_mismatches_treats_converted_payment_text_as_equivalent_to_its_source_status(roster, roster_status, information_unit_status):
    """"100_БПШП"/"100_ВПБП" ставши "порівнюваними" - НЕ повинні
    хибно позначати розбіжність, коли information_unit подає ТОЙ САМИЙ факт
    іншим написанням (вихідний статус, з якого й вийшла ця конвертація,
    PAYMENT_STATUS_CONVERSIONS) - _statuses_equivalent (generic перебір
    PAYMENT_STATUS_CONVERSIONS) і далі визнає їх рівними."""
    roster.ws.cell(row=2, column=5).value = roster_status  # 01.08
    snapshot = {
        (normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 8, 1)): [
            ("файл1.xlsx", "ПЕРШИЙ Перший Перший", None, "Посада1", "сержант", information_unit_status),
        ],
    }

    assert _find_mismatches(roster, snapshot) == []


@pytest.mark.parametrize("oblik_status, information_unit_status, should_match", [
    ("ВП", "ВП", True),
    ("ВП", "ВПС", False),
    ("ВП", "ВПСЗ", False),
    ("ВП", "ВПБП", False),
    ("ВПСЗ", "ВПБП", False),
])
def test_find_mismatches_compares_vp_and_vpsz_text_statuses_against_each_other(roster, oblik_status, information_unit_status, should_match):
    """Реальні випадки, підтверджені користувачем - повна таблиця
    порівнянь для "ВП"/"ВПСЗ" проти ІНШИХ текстових статусів
    information_unit (не лише проти числа, як у тесті вище): збігається
    лише "ВП" з "ВП" (те саме) - решта пар (навіть спорідненого "родини
    відпусток" значення - "ВПС"/"ВПСЗ"/"ВПБП") - РІЗНІ реальні причини, тож
    РОЗБІЖНІСТЬ."""
    roster.ws.cell(row=2, column=5).value = oblik_status  # 01.08
    snapshot = {
        (normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 8, 1)): [
            ("файл1.xlsx", "ПЕРШИЙ Перший Перший", None, "Посада1", "сержант", information_unit_status),
        ],
    }

    records = _find_mismatches(roster, snapshot)

    if should_match:
        assert records == []
    else:
        assert len(records) == 1
        assert records[0]["dates"] == {date(2026, 8, 1): (oblik_status, information_unit_status)}


def test_find_mismatches_includes_matching_dates_alongside_a_real_mismatch(roster):
    """Реальний випадок: файл information_unit має розбіжність лише на ОДНУ
    дату, але збігається з роcтером на ІНШУ - файл, у якого Є хоч ОДНА
    справжня розбіжність, показує ОБИДВІ дати (не лише розбіжну) - користувач
    не повинен бачити порожню клітинку там, де файл насправді дає збіжне
    значення."""
    snapshot = {
        (normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 8, 1)): [
            ("файл1.xlsx", "ПЕРШИЙ Перший Перший", None, "Посада1", "сержант", 100),
        ],
        (normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 8, 2)): [
            ("файл1.xlsx", "ПЕРШИЙ Перший Перший", None, "Посада1", "сержант", "РВЗ"),
        ],
    }

    records = _find_mismatches(roster, snapshot)

    assert len(records) == 1
    assert records[0]["dates"] == {
        date(2026, 8, 1): ("РВЗ", 100),
        date(2026, 8, 2): ("РВЗ", "РВЗ"),
    }


def test_find_mismatches_excludes_file_with_only_matching_dates(roster):
    """Файл, що ПОВНІСТЮ погоджується з роcтером на всіх датах, де є дані -
    НЕМАЄ розбіжності, тож у звіт не потрапляє взагалі (не лише порожній
    рядок без жодної розбіжності)."""
    snapshot = {
        (normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 8, 1)): [
            ("файл1.xlsx", "ПЕРШИЙ Перший Перший", None, "Посада1", "сержант", "РВЗ"),
        ],
    }

    assert _find_mismatches(roster, snapshot) == []


def test_find_mismatches_ignores_dates_where_final_value_is_none(roster_with_pidrozdil):
    """Дата-колонка роcтера ВЗАГАЛІ без значення (None) - нема з чим
    порівнювати, порівняння не відбувається (_is_comparable_status(None) є
    False, той самий шлях, що й для інших "непорівнюваних" статусів)."""
    snapshot = {
        (normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 8, 2)): [
            ("файл1.xlsx", "ПЕРШИЙ Перший Перший", "підрозділ 1", "Посада1", "сержант", 100),
        ],
    }
    # roster_with_pidrozdil - 3 дати-колонки (31.07/01.08/02.08), усі "РВЗ" -
    # приберемо значення з 02.08, щоб перевірити None-гілку.
    col_by_date = {d: c for c, d in roster_with_pidrozdil.date_columns}
    roster_with_pidrozdil.ws.cell(row=2, column=col_by_date[date(2026, 8, 2)]).value = None

    assert _find_mismatches(roster_with_pidrozdil, snapshot) == []


def test_find_mismatches_ignores_person_not_in_snapshot(roster):
    assert _find_mismatches(roster, {}) == []


def test_find_mismatches_groups_multiple_mismatching_dates_into_one_record(roster):
    snapshot = {
        (normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 8, 1)): [
            ("файл1.xlsx", "ПЕРШИЙ Перший Перший", None, "Посада1", "сержант", 100),
        ],
        (normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 8, 2)): [
            ("файл1.xlsx", "ПЕРШИЙ Перший Перший", None, "Посада1", "сержант", 30),
        ],
    }

    records = _find_mismatches(roster, snapshot)

    assert len(records) == 1
    assert records[0]["dates"] == {
        date(2026, 8, 1): ("РВЗ", 100),
        date(2026, 8, 2): ("РВЗ", 30),
    }


def test_find_mismatches_creates_separate_records_for_different_files(roster):
    """Розбіжність з ДВОМА різними файлами - ДВА окремих записи (файл ЗАВЖДИ
    рівно один на запис), а не один запис на кількох файлів."""
    snapshot = {
        (normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 8, 1)): [
            ("файл1.xlsx", "ПЕРШИЙ Перший Перший", None, "Посада1", "сержант", 100),
            ("файл2.xlsx", "ПЕРШИЙ Перший Перший", None, "Посада1", "сержант", 30),
        ],
    }

    records = _find_mismatches(roster, snapshot)

    assert len(records) == 2
    assert sorted(r["file_name"] for r in records) == ["файл1.xlsx", "файл2.xlsx"]


def test_find_mismatches_tracks_both_roster_and_file_pib_raw(roster):
    """Реальний випадок: файл information_unit подає ПІБ, СХОЖИЙ, але не
    ІДЕНТИЧНИЙ (напр. зайвий пробіл) на роcтерове написання - обидва
    варіанти написання мають зберігатись окремо (roster_pib_raw/
    file_pib_raw), щоб write_mismatch_report міг порівняти й показати
    розбіжність, якщо вона є."""
    snapshot = {
        (normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 8, 1)): [
            ("файл1.xlsx", "ПЕРШИЙ Перший Перший ", None, "Посада1", "сержант", 100),
        ],
    }

    records = _find_mismatches(roster, snapshot)

    assert records[0]["roster_pib_raw"] == "ПЕРШИЙ Перший Перший"
    assert records[0]["file_pib_raw"] == "ПЕРШИЙ Перший Перший "


def test_find_mismatches_includes_roster_and_file_pidrozdil(roster_with_pidrozdil):
    snapshot = {
        (normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 8, 1)): [
            ("файл1.xlsx", "ПЕРШИЙ Перший Перший", "підрозділ 1", "Посада1", "сержант", 100),
        ],
    }

    records = _find_mismatches(roster_with_pidrozdil, snapshot)

    assert records[0]["roster_pidrozdil"] == "підрозділ 1"
    assert records[0]["file_pidrozdil"] == "підрозділ 1"


def test_find_mismatches_reports_none_roster_pidrozdil_when_roster_has_no_such_column(roster):
    snapshot = {
        (normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 8, 1)): [
            ("файл1.xlsx", "ПЕРШИЙ Перший Перший", "підрозділ 1", "Посада1", "сержант", 100),
        ],
    }

    records = _find_mismatches(roster, snapshot)

    assert records[0]["roster_pidrozdil"] is None
    assert records[0]["file_pidrozdil"] == "підрозділ 1"


def test_find_mismatches_includes_people_present_only_in_information_unit(roster):
    """Реальний випадок: людина є в файлі information_unit, але ВЗАГАЛІ
    відсутня в ОБЛІК для виплат.xlsx (не в ростері) - раніше мовчки зникала
    зі звіту (основний прохід іде ПО РОСТЕРУ), тепер має зʼявитись."""
    snapshot = {
        (normalize_name("ТРЕТІЙ Третій Третій"), date(2026, 8, 1)): [
            ("файл1.xlsx", "ТРЕТІЙ Третій Третій", "підрозділ 1", "Посада3", "матрос", 100),
        ],
    }

    records = _find_mismatches(roster, snapshot)

    assert len(records) == 1
    assert records[0]["file_name"] == "файл1.xlsx"
    assert records[0]["roster_pib_raw"] == pmc._NOT_IN_ROSTER_LABEL
    assert records[0]["file_pib_raw"] == "ТРЕТІЙ Третій Третій"
    assert records[0]["roster_pidrozdil"] == pmc._NOT_IN_ROSTER_LABEL
    assert records[0]["roster_posada"] == pmc._NOT_IN_ROSTER_LABEL
    assert records[0]["roster_zvannya"] == pmc._NOT_IN_ROSTER_LABEL
    assert records[0]["file_pidrozdil"] == "підрозділ 1"
    assert records[0]["file_posada"] == "Посада3"
    assert records[0]["dates"] == {date(2026, 8, 1): (pmc._NOT_IN_ROSTER_LABEL, 100)}


def test_find_mismatches_groups_missing_person_dates_across_multiple_files(roster):
    snapshot = {
        (normalize_name("ТРЕТІЙ Третій Третій"), date(2026, 8, 1)): [
            ("файл1.xlsx", "ТРЕТІЙ Третій Третій", None, "Посада3", "матрос", 100),
        ],
        (normalize_name("ТРЕТІЙ Третій Третій"), date(2026, 8, 2)): [
            ("файл1.xlsx", "ТРЕТІЙ Третій Третій", None, "Посада3", "матрос", 30),
            ("файл2.xlsx", "ТРЕТІЙ Третій Третій", None, "Посада3", "матрос", 100),
        ],
    }

    records = _find_mismatches(roster, snapshot)

    assert len(records) == 2
    by_file = {r["file_name"]: r for r in records}
    assert by_file["файл1.xlsx"]["dates"] == {
        date(2026, 8, 1): (pmc._NOT_IN_ROSTER_LABEL, 100),
        date(2026, 8, 2): (pmc._NOT_IN_ROSTER_LABEL, 30),
    }
    assert by_file["файл2.xlsx"]["dates"] == {date(2026, 8, 2): (pmc._NOT_IN_ROSTER_LABEL, 100)}


def test_find_mismatches_dedupes_files_with_identical_content_for_missing_from_roster_person(roster):
    """Той самий дедуплікаційний принцип (test_find_mismatches_dedupes_files_
    with_identical_content), але для людини, ВІДСУТНЬОЇ в роcтері
    (_missing_from_roster_records) - ДВА файли з ідентичними даними теж
    мають зводитись до ОДНОГО запису."""
    snapshot = {
        (normalize_name("ТРЕТІЙ Третій Третій"), date(2026, 8, 1)): [
            ("файл_б.xlsx", "ТРЕТІЙ Третій Третій", "підрозділ 1", "Посада3", "матрос", 100),
            ("файл_а.xlsx", "ТРЕТІЙ Третій Третій", "підрозділ 1", "Посада3", "матрос", 100),
        ],
    }

    records = _find_mismatches(roster, snapshot)

    assert len(records) == 1
    assert records[0]["file_name"] == "файл_а.xlsx"


def test_surname_firstname_key_returns_first_two_words():
    assert pmc._surname_firstname_key("ПЕРШИЙ ПЕРШИЙ ПЕРШИЙ") == "ПЕРШИЙ ПЕРШИЙ"


def test_surname_firstname_key_returns_whole_string_when_single_word():
    assert pmc._surname_firstname_key("ПЕРШИЙ") == "ПЕРШИЙ"


def test_find_mismatches_shows_real_roster_pib_when_only_patronymic_differs(roster):
    """Реальний випадок: файл information_unit подає ТЕ САМЕ
    прізвище+ім'я, але ІНШЕ по-батькові (друкарська помилка) -
    normalize_name дає інший ключ, тож людину раніше показували як
    "відсутню в ОБЛІК.xlsx" (загальний напис), хоча в ростері Є ЄДИНИЙ
    схожий кандидат - роcтерова сторона тепер має показати РЕАЛЬНЕ ПІБ і
    поточний статус цього кандидата, щоб розбіжність у написанні було видно
    поряд, а не ховалась за загальним написом."""
    snapshot = {
        (normalize_name("ПЕРШИЙ Перший Перекший"), date(2026, 8, 1)): [
            ("файл1.xlsx", "ПЕРШИЙ Перший Перекший", None, "Посада1", "сержант", 100),
        ],
    }

    records = _find_mismatches(roster, snapshot)

    assert len(records) == 1
    assert records[0]["roster_pib_raw"] == "ПЕРШИЙ Перший Перший"
    assert records[0]["file_pib_raw"] == "ПЕРШИЙ Перший Перекший"
    assert records[0]["roster_posada"] == "Посада1"
    assert records[0]["roster_zvannya"] == "сержант"
    assert records[0]["dates"] == {date(2026, 8, 1): ("РВЗ", 100)}


def test_find_mismatches_does_not_guess_when_multiple_roster_candidates_share_surname_and_firstname(tmp_path):
    """Двоє РІЗНИХ роcтерових людей з однаковим Прізвище+Ім'я (лише
    по-батькові різне) - неоднозначно, хто з них "той самий" - краще
    показати загальний напис "не знайдено", ніж вгадати неправильну
    людину."""
    path = _write_roster(tmp_path / "ОБЛІК.xlsx", [
        ["Посада1", "сержант", "ПЕРШИЙ Перший Перший", "РВЗ", "РВЗ", "РВЗ"],
        ["Посада2", "матрос", "ПЕРШИЙ Перший Другший", "РВЗ", "РВЗ", "РВЗ"],
    ])
    roster_ambiguous = Timesheet(path, "Табель")
    snapshot = {
        (normalize_name("ПЕРШИЙ Перший Третший"), date(2026, 8, 1)): [
            ("файл1.xlsx", "ПЕРШИЙ Перший Третший", None, "Посада3", "матрос", 100),
        ],
    }

    records = _find_mismatches(roster_ambiguous, snapshot)

    assert len(records) == 1
    assert records[0]["roster_pib_raw"] == pmc._NOT_IN_ROSTER_LABEL


def test_find_mismatches_falls_back_to_placeholder_when_candidate_has_no_matching_date_column(roster):
    """Кандидат роcтера ЗНАЙДЕНИЙ (унікальний за Прізвище+Ім'я), але
    snapshot дата виходить за межі дат-колонок роcтера - для ЦІЄЇ дати
    роcтерове значення - загальний плейсхолдер, а не KeyError."""
    snapshot = {
        (normalize_name("ПЕРШИЙ Перший Перекший"), date(2026, 9, 1)): [
            ("файл1.xlsx", "ПЕРШИЙ Перший Перекший", None, "Посада1", "сержант", 100),
        ],
    }

    records = _find_mismatches(roster, snapshot)

    assert records[0]["dates"] == {date(2026, 9, 1): (pmc._NOT_IN_ROSTER_LABEL, 100)}


def test_find_mismatches_includes_matching_non_comparable_dates_alongside_a_real_mismatch(roster):
    """Реальний випадок: дата з НЕ-порівнюваним статусом
    (напр. "ВПСЗ"), де файл ПОГОДЖУЄТЬСЯ з роcтером - раніше повністю
    пропускалась (навіть коли БУВ хоч ОДИН справжній mismatch на ІНШУ дату,
    що й так показує цей рядок звіту) - тепер має зʼявитись у "історії"
    файлу як звичайний збіг (клітинка без заливки), а не порожня."""
    roster.ws.cell(row=2, column=5).value = "ВПСЗ"  # 01.08 - непорівнюваний, ЗБІГАЄТЬСЯ з файлом
    snapshot = {
        (normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 8, 1)): [
            ("файл1.xlsx", "ПЕРШИЙ Перший Перший", None, "Посада1", "сержант", "ВПСЗ"),
        ],
        (normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 8, 2)): [
            ("файл1.xlsx", "ПЕРШИЙ Перший Перший", None, "Посада1", "сержант", 100),  # справжня розбіжність (РВЗ != 100)
        ],
    }

    records = _find_mismatches(roster, snapshot)

    assert len(records) == 1
    assert records[0]["dates"] == {
        date(2026, 8, 1): ("ВПСЗ", "ВПСЗ"),
        date(2026, 8, 2): ("РВЗ", 100),
    }


def test_find_mismatches_shows_non_comparable_disagreement_without_it_alone_triggering_inclusion(roster):
    """Не-порівнюваний статус, що НЕ збігається з файлом (напр. "ВЛК" vs
    100) - НЕ сам по собі створює запис (has_mismatch не спрацьовує через
    нього), але якщо рядок ВЖЕ показується через ІНШУ, справжню розбіжність
    - ця дата теж зʼявляється (як звичайна незбіжність - жовта), для
    повної "історії" файлу."""
    roster.ws.cell(row=2, column=5).value = "ВЛК"  # 01.08 - непорівнюваний, НЕ збігається з файлом
    snapshot = {
        (normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 8, 1)): [
            ("файл1.xlsx", "ПЕРШИЙ Перший Перший", None, "Посада1", "сержант", 100),
        ],
        (normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 8, 2)): [
            ("файл1.xlsx", "ПЕРШИЙ Перший Перший", None, "Посада1", "сержант", 999),  # справжня розбіжність
        ],
    }

    records = _find_mismatches(roster, snapshot)

    assert len(records) == 1
    assert records[0]["dates"] == {
        date(2026, 8, 1): ("ВЛК", 100),
        date(2026, 8, 2): ("РВЗ", 999),
    }


def test_find_mismatches_ignores_person_whose_only_dates_are_non_comparable_disagreements(roster):
    """Якщо ЄДИНА розбіжність людини - на непорівнюваній даті (напр. "СЗЧ"
    vs 100, без ЖОДНОЇ справжньої розбіжності на ІНШУ дату) - запис у звіт
    НЕ потрапляє взагалі (те саме, що test_find_mismatches_ignores_dates_
    with_a_non_comparable_status, але явно перевіряє, що dates-словник теж
    не "просочується" в порожній запис)."""
    roster.ws.cell(row=2, column=5).value = "СЗЧ"
    snapshot = {
        (normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 8, 1)): [
            ("файл1.xlsx", "ПЕРШИЙ Перший Перший", None, "Посада1", "сержант", 100),
        ],
    }

    assert _find_mismatches(roster, snapshot) == []


def test_find_mismatches_treats_ppd_and_its_converted_number_as_equivalent(roster):
    """Реальний випадок: apply_payment_values (content/oblik_timesheet.py)
    ВЖЕ конвертував базовий статус "ППД" у фіксоване число 10
    (PAYMENT_STATUS_CONVERSIONS) з боку ОБЛІК для виплат, а файл
    information_unit - свій ВЛАСНИЙ, незалежний словник статусів - і далі
    каже текстом "ППД" для тієї самої дати. Це ТА САМА реальна ситуація,
    записана по-різному, а НЕ розбіжність."""
    roster.ws.cell(row=2, column=5).value = 10  # 01.08 - вже конвертоване ППД -> 10
    snapshot = {
        (normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 8, 1)): [
            ("файл1.xlsx", "ПЕРШИЙ Перший Перший", None, "Посада1", "сержант", "ППД"),
        ],
    }

    assert _find_mismatches(roster, snapshot) == []


@pytest.mark.parametrize("roster_status", ["БЗ", "полон", "Інт"])
def test_find_mismatches_treats_bz_and_rozp_as_equivalent_via_priority(roster, roster_status):
    """PAYMENT_STATUS_PRIORITY (constants.py, керовано користувачем
    самостійно) - реальний випадок, підтверджений користувачем: роcтерове
    ФІНАЛЬНЕ значення "БЗ" (зниклий безвісті; так само "полон" і "Інт", які
    колись разом з "БЗ" були спільним "100_БЗ") і "Розп" (розпорядження) з
    information_unit - статус МАЄ визначеного переможця над "Розп" у цій
    парі, тож ЦЕ НЕ розбіжність, а лише підтвердження того самого факту з
    нижчим пріоритетом - error_mis_statuses.xlsx НЕ повинен показувати цей
    запис."""
    roster.ws.cell(row=2, column=5).value = roster_status  # 01.08
    snapshot = {
        (normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 8, 1)): [
            ("файл1.xlsx", "ПЕРШИЙ Перший Перший", None, "Посада1", "сержант", "Розп"),
        ],
    }

    assert _find_mismatches(roster, snapshot) == []


@pytest.mark.parametrize("information_unit_status", ["БЗВП", "Адап", "НОВ"])
def test_find_mismatches_treats_bzvp_and_adap_and_their_converted_number_as_equivalent(roster, information_unit_status):
    """Той самий принцип, що й ППД/10 вище, але через PAYMENT_STATUS_
    OVERRIDES[DEFAULT_STATUS] (constants.py) замість PAYMENT_STATUS_
    CONVERSIONS: apply_payment_values ВЖЕ замінив "РВЗ" на 10, бо файл
    information_unit ОДНОЗНАЧНО казав "БЗВП"/"Адап"/"НОВ" - цей звіт звіряється з
    ТИМ САМИМ файлом, тож "10" і цей статус - ТА САМА реальна ситуація, а не
    розбіжність."""
    roster.ws.cell(row=2, column=5).value = 10  # 01.08 - вже замінене БЗВП/Адап -> 10
    snapshot = {
        (normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 8, 1)): [
            ("файл1.xlsx", "ПЕРШИЙ Перший Перший", None, "Посада1", "сержант", information_unit_status),
        ],
    }

    assert _find_mismatches(roster, snapshot) == []


def test_find_mismatches_treats_vd_bzvp_and_its_converted_number_as_equivalent(roster):
    """Реальний випадок: apply_payment_values
    ВЖЕ замінив "ВД" на 10, бо файл information_unit ОДНОЗНАЧНО казав
    "БЗВП" (PAYMENT_STATUS_OVERRIDES["ВД"], constants.py) - цей звіт
    звіряється з ТИМ САМИМ файлом, тож "10" і "БЗВП" - ТА САМА реальна
    ситуація, а не розбіжність (на відміну від "ВД" vs "БЗВП" САМИХ ПО
    СОБІ, коли override НЕ спрацював - це й далі справжня розбіжність)."""
    roster.ws.cell(row=2, column=5).value = 10  # 01.08 - вже замінене ВД+БЗВП -> 10
    snapshot = {
        (normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 8, 1)): [
            ("файл1.xlsx", "ПЕРШИЙ Перший Перший", None, "Посада1", "сержант", "БЗВП"),
        ],
    }

    assert _find_mismatches(roster, snapshot) == []


def test_find_mismatches_dedupes_files_with_identical_content(roster):
    """Реальний випадок: ДВА файли з ледь різними назвами (напр. одна зайва
    пробіл) подають АБСОЛЮТНО ІДЕНТИЧНІ дані для ОДНІЄЇ людини - типова
    причина: файл випадково задубльовано на диску. Лишає лише ОДИН запис
    (файл з алфавітно першою назвою), а не два однакових рядки в звіті."""
    snapshot = {
        (normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 8, 1)): [
            ("файл_б.xlsx", "ПЕРШИЙ Перший Перший", None, "Посада1", "сержант", 100),
            ("файл_а.xlsx", "ПЕРШИЙ Перший Перший", None, "Посада1", "сержант", 100),
        ],
    }

    records = _find_mismatches(roster, snapshot)

    assert len(records) == 1
    assert records[0]["file_name"] == "файл_а.xlsx"


def test_find_mismatches_keeps_files_with_differing_content_separate(roster):
    """Два файли з РІЗНИМИ значеннями (навіть якщо для ІНШИХ людей вони
    можуть частково збігатись) - НЕ дублікати, лишаються окремими записами -
    дедуплікація не повинна ховати справжні розбіжності між підрозділами."""
    snapshot = {
        (normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 8, 1)): [
            ("файл1.xlsx", "ПЕРШИЙ Перший Перший", None, "Посада1", "сержант", 100),
            ("файл2.xlsx", "ПЕРШИЙ Перший Перший", None, "Посада1", "сержант", 30),
        ],
    }

    records = _find_mismatches(roster, snapshot)

    assert len(records) == 2


def test_find_mismatches_does_not_duplicate_people_that_are_in_the_roster(roster):
    """Людина, яка Є в ростері - НЕ повинна ще й потрапити в
    _missing_from_roster_records, навіть якщо вона теж є в snapshot."""
    snapshot = {
        (normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 8, 1)): [
            ("файл1.xlsx", "ПЕРШИЙ Перший Перший", None, "Посада1", "сержант", 100),
        ],
    }

    records = _find_mismatches(roster, snapshot)

    assert len(records) == 1
    assert records[0]["dates"] == {date(2026, 8, 1): ("РВЗ", 100)}  # не _NOT_IN_ROSTER_LABEL


# -------------------------
# read_information_unit_snapshot
# -------------------------

def test_read_information_unit_snapshot_includes_file_attribution_from_tabel(tmp_path):
    wb = Workbook()
    ws = wb.worksheets[0]
    ws.title = "ТАБЕЛЬ"
    for col_idx, text in enumerate(["Посада", "Звання", "ПІБ", "ДАТА"], start=1):
        ws.cell(row=1, column=col_idx, value=text)
    ws.cell(row=2, column=4, value=datetime(2026, 8, 1))
    ws.cell(row=3, column=1, value="Посада1")
    ws.cell(row=3, column=2, value="сержант")
    ws.cell(row=3, column=3, value="ПЕРШИЙ Перший Перший")
    ws.cell(row=3, column=4, value=100)
    wb.save(str(tmp_path / "рота.xlsx"))

    snapshot, skipped = iur.read_information_unit_snapshot(str(tmp_path))

    assert skipped == []
    assert snapshot[(normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 8, 1))] == [
        ("рота.xlsx", "ПЕРШИЙ Перший Перший", None, "Посада1", "сержант", 100, "ТАБЕЛЬ"),
    ]


def test_read_information_unit_snapshot_reads_tabel_pidrozdil_column(tmp_path):
    wb = Workbook()
    ws = wb.worksheets[0]
    ws.title = "ТАБЕЛЬ"
    for col_idx, text in enumerate(["ПІДРОЗДІЛ", "Посада", "Звання", "ПІБ", "ДАТА"], start=1):
        ws.cell(row=1, column=col_idx, value=text)
    ws.cell(row=2, column=5, value=datetime(2026, 8, 1))
    ws.cell(row=3, column=1, value="підрозділ 1")
    ws.cell(row=3, column=2, value="Посада1")
    ws.cell(row=3, column=3, value="сержант")
    ws.cell(row=3, column=4, value="ПЕРШИЙ Перший Перший")
    ws.cell(row=3, column=5, value=100)
    wb.save(str(tmp_path / "рота.xlsx"))

    snapshot, skipped = iur.read_information_unit_snapshot(str(tmp_path))

    assert skipped == []
    assert snapshot[(normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 8, 1))] == [
        ("рота.xlsx", "ПЕРШИЙ Перший Перший", "підрозділ 1", "Посада1", "сержант", 100, "ТАБЕЛЬ"),
    ]


def test_read_information_unit_snapshot_reads_tabel_with_dates_in_row1(tmp_path):
    """Реальний випадок: аркуш ТАБЕЛЬ з датами ОДРАЗУ в рядку 1 (дані - з
    рядка 2, а не з рядка 3) - той самий структурний варіант, що й
    information_unit_reader (той самий _tabel_date_row_and_columns)."""
    wb = Workbook()
    ws = wb.worksheets[0]
    ws.title = "ТАБЕЛЬ"
    for col_idx, text in enumerate(["Посада", "Звання", "ПІБ"], start=1):
        ws.cell(row=1, column=col_idx, value=text)
    ws.cell(row=1, column=4, value=datetime(2026, 8, 1))
    ws.cell(row=2, column=1, value="Командир роти")
    ws.cell(row=2, column=2, value="старший лейтенант")
    ws.cell(row=2, column=3, value="ПЕРШИЙ Перший Перший")
    ws.cell(row=2, column=4, value=100)
    wb.save(str(tmp_path / "підрозділ 1.xlsx"))

    snapshot, skipped = iur.read_information_unit_snapshot(str(tmp_path))

    assert skipped == []
    assert snapshot[(normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 8, 1))] == [
        ("підрозділ 1.xlsx", "ПЕРШИЙ Перший Перший", None, "Командир роти", "старший лейтенант", 100, "ТАБЕЛЬ"),
    ]


def test_read_information_unit_snapshot_reads_xls_tabel_sheet(tmp_path):
    """Реальний випадок: файл цієї теки у старому бінарному форматі (.xls) -
    раніше мовчки потрапляв у skipped, тепер читається так само, як .xlsx
    (content/information_unit_reader._load_workbook/_XlsWorkbookAdapter,
    той самий шлях, що й read_payment_values)."""
    wb = xlwt.Workbook(encoding="utf-8")
    ws = wb.add_sheet("ТАБЕЛЬ")
    for col_idx, text in enumerate(["Посада", "Звання", "ПІБ"]):
        ws.write(0, col_idx, text)
    ws.write(0, 3, datetime(2026, 8, 1), _XLS_DATE_STYLE)
    ws.write(1, 0, "Посада1")
    ws.write(1, 1, "сержант")
    ws.write(1, 2, "ПЕРШИЙ Перший Перший")
    ws.write(1, 3, 100)
    wb.save(str(tmp_path / "підрозділ 1.xls"))

    snapshot, skipped = iur.read_information_unit_snapshot(str(tmp_path))

    assert skipped == []
    assert snapshot[(normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 8, 1))] == [
        ("підрозділ 1.xls", "ПЕРШИЙ Перший Перший", None, "Посада1", "сержант", 100, "ТАБЕЛЬ"),
    ]


def test_read_information_unit_snapshot_includes_file_attribution_from_bchs(tmp_path):
    wb = Workbook()
    ws = wb.worksheets[0]
    ws.title = "БЧС"
    ws.cell(row=1, column=1, value="ВЗВОД ЗВ'ЯЗКУ 08.08.2026")
    header = ["Посада", "Звання", "ПРІЗВИЩЕ ім'я по батькові", "БЧС", "Виплата додактової винагороди"]
    for col_idx, text in enumerate(header, start=1):
        ws.cell(row=2, column=col_idx, value=text)
    ws.cell(row=3, column=1, value="Посада1")
    ws.cell(row=3, column=2, value="матрос")
    ws.cell(row=3, column=3, value="ПЕРШИЙ Перший Перший")
    ws.cell(row=3, column=4, value="РВЗ")
    ws.cell(row=3, column=5, value=100)
    wb.save(str(tmp_path / "БЧС Підрозділ1 08.08.2026.xlsx"))

    snapshot, skipped = iur.read_information_unit_snapshot(str(tmp_path))

    assert skipped == []
    assert snapshot[(normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 8, 8))] == [
        ("БЧС Підрозділ1 08.08.2026.xlsx", "ПЕРШИЙ Перший Перший", None, "Посада1", "матрос", 100, None),
    ]


def test_read_information_unit_snapshot_reads_bchs_pidrozdil_column(tmp_path):
    wb = Workbook()
    ws = wb.worksheets[0]
    ws.title = "БЧС"
    ws.cell(row=1, column=1, value="ВЗВОД ЗВ'ЯЗКУ 08.08.2026")
    header = ["ПІДРОЗДІЛ", "Посада", "Звання", "ПРІЗВИЩЕ ім'я по батькові", "БЧС", "Виплата додактової винагороди"]
    for col_idx, text in enumerate(header, start=1):
        ws.cell(row=2, column=col_idx, value=text)
    ws.cell(row=3, column=1, value="Підрозділ1")
    ws.cell(row=3, column=2, value="Посада1")
    ws.cell(row=3, column=3, value="матрос")
    ws.cell(row=3, column=4, value="ПЕРШИЙ Перший Перший")
    ws.cell(row=3, column=5, value="РВЗ")
    ws.cell(row=3, column=6, value=100)
    wb.save(str(tmp_path / "БЧС Підрозділ1 08.08.2026.xlsx"))

    snapshot, skipped = iur.read_information_unit_snapshot(str(tmp_path))

    assert skipped == []
    assert snapshot[(normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 8, 8))] == [
        ("БЧС Підрозділ1 08.08.2026.xlsx", "ПЕРШИЙ Перший Перший", "Підрозділ1", "Посада1", "матрос", 100, None),
    ]


def test_read_information_unit_snapshot_skips_unsupported_extension(tmp_path):
    (tmp_path / "стара.doc").write_text("не таблиця взагалі")

    snapshot, skipped = iur.read_information_unit_snapshot(str(tmp_path))

    assert snapshot == {}
    assert len(skipped) == 1
    assert "не підтримується" in skipped[0]["reason"]


def test_read_information_unit_snapshot_skips_office_lock_file(tmp_path):
    """Той самий випадок, що й read_payment_values - lock-файл Excel
    ("~$Назва.xlsx") тихо пропускається, а не спричиняє крах читання."""
    (tmp_path / "~$рота.xlsx").write_text("lock-файл, не справжня книга")

    snapshot, skipped = iur.read_information_unit_snapshot(str(tmp_path))

    assert snapshot == {}
    assert skipped == []


def test_read_information_unit_snapshot_skips_a_corrupted_file_and_still_reads_the_rest(tmp_path):
    """Той самий випадок, що й read_payment_values - ОДИН пошкоджений файл
    (не дійсний zip-архів попри розширення .xlsx) не повинен зупиняти
    прогін для решти, справних файлів; записується в skipped із причиною."""
    (tmp_path / "пошкоджена.xlsx").write_bytes(b"garbage, not a real workbook")
    wb = Workbook()
    ws = wb.worksheets[0]
    ws.title = "Табель"
    for col_idx, text in enumerate(["Посада", "Звання", "ПІБ", "ДАТА"], start=1):
        ws.cell(row=1, column=col_idx, value=text)
    ws.cell(row=2, column=4, value=date(2026, 8, 1))
    ws.cell(row=3, column=1, value="Посада1")
    ws.cell(row=3, column=2, value="сержант")
    ws.cell(row=3, column=3, value="ПЕРШИЙ Перший Перший")
    ws.cell(row=3, column=4, value=100)
    wb.save(str(tmp_path / "рота.xlsx"))

    snapshot, skipped = iur.read_information_unit_snapshot(str(tmp_path))

    assert snapshot[(normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 8, 1))] == [
        ("рота.xlsx", "ПЕРШИЙ Перший Перший", None, "Посада1", "сержант", 100, "Табель"),
    ]
    assert len(skipped) == 1
    assert "пошкоджена.xlsx" in skipped[0]["reason"]


def test_read_information_unit_snapshot_skips_file_with_neither_source_readable(tmp_path):
    wb = Workbook()
    wb.worksheets[0].title = "Щось інше"
    wb.save(str(tmp_path / "порожній.xlsx"))

    snapshot, skipped = iur.read_information_unit_snapshot(str(tmp_path))

    assert snapshot == {}
    assert len(skipped) == 1
    assert "не знайдено аркуш ТАБЕЛЬ" in skipped[0]["reason"]


def test_read_information_unit_snapshot_records_non_default_bchs_status(tmp_path):
    wb = Workbook()
    ws = wb.worksheets[0]
    ws.title = "БЧС"
    ws.cell(row=1, column=1, value="ВЗВОД ЗВ'ЯЗКУ 08.08.2026")
    header = ["Посада", "Звання", "ПРІЗВИЩЕ ім'я по батькові", "БЧС", "Виплата додактової винагороди"]
    for col_idx, text in enumerate(header, start=1):
        ws.cell(row=2, column=col_idx, value=text)
    ws.cell(row=3, column=1, value="Посада1")
    ws.cell(row=3, column=2, value="матрос")
    ws.cell(row=3, column=3, value="ДРУГИЙ Другий Другий")
    ws.cell(row=3, column=4, value="ВД")
    ws.cell(row=3, column=5, value=100)
    wb.save(str(tmp_path / "БЧС Підрозділ1 08.08.2026.xlsx"))

    snapshot, skipped = iur.read_information_unit_snapshot(str(tmp_path))

    assert skipped == []
    assert snapshot[(normalize_name("ДРУГИЙ Другий Другий"), date(2026, 8, 8))] == [
        ("БЧС Підрозділ1 08.08.2026.xlsx", "ДРУГИЙ Другий Другий", None, "Посада1", "матрос", "ВД", None),
    ]


def test_normalize_for_compare_treats_none_as_empty_string():
    assert pmc._normalize_for_compare(None) == ""


def test_tabel_label_columns_ignores_non_string_header_cells():
    wb = Workbook()
    ws = wb.worksheets[0]
    ws.cell(row=1, column=1, value=123)  # нетекстова клітинка - не має падати
    ws.cell(row=1, column=2, value="ПІДРОЗДІЛ")
    ws.cell(row=1, column=3, value="ПОСАДА")
    ws.cell(row=1, column=4, value="ЗВАННЯ")

    pidrozdil_col, posada_col, zvannya_col = iur._tabel_label_columns(ws)

    assert pidrozdil_col == 2
    assert posada_col == 3
    assert zvannya_col == 4


def test_read_tabel_snapshot_reports_when_pib_column_missing():
    wb = Workbook()
    ws = wb.worksheets[0]
    ws.title = "ТАБЕЛЬ"
    ws.cell(row=1, column=1, value="Щось")
    ws.cell(row=2, column=2, value=datetime(2026, 8, 1))

    reason = iur._read_tabel_sheet(wb, "рота.xlsx", {})

    assert reason is not None
    assert "колонку ПІБ" in reason


def test_read_tabel_snapshot_skips_rows_with_empty_pib():
    wb = Workbook()
    ws = wb.worksheets[0]
    ws.title = "ТАБЕЛЬ"
    for col_idx, text in enumerate(["Посада", "Звання", "ПІБ", "ДАТА"], start=1):
        ws.cell(row=1, column=col_idx, value=text)
    ws.cell(row=2, column=4, value=datetime(2026, 8, 1))
    # рядок 3 - порожній ПІБ, має бути пропущений без падіння.
    ws.cell(row=4, column=1, value="Посада1")
    ws.cell(row=4, column=2, value="сержант")
    ws.cell(row=4, column=3, value="ПЕРШИЙ Перший Перший")
    ws.cell(row=4, column=4, value=100)

    snapshot = {}
    reason = iur._read_tabel_sheet(wb, "рота.xlsx", snapshot)

    assert reason is None
    assert snapshot[(normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 8, 1))] == [
        ("рота.xlsx", "ПЕРШИЙ Перший Перший", None, "Посада1", "сержант", 100, "ТАБЕЛЬ"),
    ]


def test_read_bchs_snapshot_reports_when_no_date_found():
    wb = Workbook()
    ws = wb.worksheets[0]
    ws.title = "БЧС"
    ws.cell(row=1, column=1, value="ЯКИЙСЬ ВЗВОД")

    reason = iur._read_bchs_sheet(wb, "без_дати.xlsx", {})

    assert reason is not None
    assert "не вдалось визначити дату" in reason


def test_read_bchs_snapshot_reports_when_pib_column_missing():
    wb = Workbook()
    ws = wb.worksheets[0]
    ws.title = "БЧС"
    ws.cell(row=1, column=1, value="ВЗВОД 08.08.2026")
    ws.cell(row=2, column=1, value="Посада")

    reason = iur._read_bchs_sheet(wb, "рота.xlsx", {})

    assert reason is not None
    assert "колонку ПІБ" in reason


def test_read_bchs_snapshot_skips_rows_with_empty_pib():
    wb = Workbook()
    ws = wb.worksheets[0]
    ws.title = "БЧС"
    ws.cell(row=1, column=1, value="ВЗВОД ЗВ'ЯЗКУ 08.08.2026")
    header = ["Посада", "Звання", "ПРІЗВИЩЕ ім'я по батькові", "БЧС", "Виплата додактової винагороди"]
    for col_idx, text in enumerate(header, start=1):
        ws.cell(row=2, column=col_idx, value=text)
    # рядок 3 - порожній ПІБ (напр. рядок-підзаголовок), має бути пропущений.
    ws.cell(row=4, column=1, value="Посада1")
    ws.cell(row=4, column=2, value="матрос")
    ws.cell(row=4, column=3, value="ПЕРШИЙ Перший Перший")
    ws.cell(row=4, column=4, value="РВЗ")
    ws.cell(row=4, column=5, value=100)

    snapshot = {}
    reason = iur._read_bchs_sheet(wb, "рота.xlsx", snapshot)

    assert reason is None
    assert snapshot[(normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 8, 8))] == [
        ("рота.xlsx", "ПЕРШИЙ Перший Перший", None, "Посада1", "матрос", 100, None),
    ]


# -------------------------
# write_mismatch_report
# -------------------------

def _record(**overrides):
    base = {
        "file_name": "файл1.xlsx",
        "roster_pib_raw": "ПЕРШИЙ Перший Перший", "file_pib_raw": "ПЕРШИЙ Перший Перший",
        "roster_pidrozdil": "підрозділ 1", "roster_posada": "Посада1", "roster_zvannya": "сержант",
        "file_pidrozdil": "підрозділ 1", "file_posada": "Посада1", "file_zvannya": "сержант",
        "dates": {date(2026, 8, 1): ("РВЗ", 100)},
    }
    base.update(overrides)
    return base


def test_write_mismatch_report_merges_pib_and_matching_labels(tmp_path):
    output_path = tmp_path / "error_mis_statuses.xlsx"

    pmc.write_mismatch_report([_record()], str(output_path))

    wb = load_workbook(str(output_path))
    ws = wb["Розбіжності БЧС"]
    assert ws.cell(row=1, column=1).value == "Назва файлу"
    assert ws.cell(row=1, column=2).value == "Підрозділ"
    assert ws.cell(row=1, column=5).value == "ПІБ"
    assert ws.cell(row=1, column=6).value == "Ігнорувати"
    assert ws.cell(row=1, column=7).value == datetime(2026, 8, 1)  # дата - ОКРЕМА колонка, як в ОБЛІК.xlsx
    assert ws.cell(row=2, column=1).value == "ОБЛІК для виплат (за рапортами)"
    assert ws.cell(row=3, column=1).value == "файл1.xlsx"
    assert ws.cell(row=2, column=5).value == "ПЕРШИЙ Перший Перший"
    merged = {str(rng) for rng in ws.merged_cells.ranges}
    assert "B2:B3" in merged  # Підрозділ збігається - об'єднана
    assert "C2:C3" in merged  # Посада збігається - об'єднана
    assert "D2:D3" in merged  # Звання збігається - об'єднана
    assert "E2:E3" in merged  # ПІБ збігається - об'єднана
    assert "F2:F3" in merged  # "Ігнорувати" - одна на пару рядків
    assert ws.cell(row=2, column=7).value == "РВЗ"
    assert ws.cell(row=3, column=7).value == 100
    assert [str(validation.sqref) for validation in ws.data_validations.dataValidation] == ["F2"]


def test_write_mismatch_report_uses_a_separate_column_per_date(tmp_path):
    """Рішення користувача: структура колонок як в ОБЛІК.xlsx:
    кожна дата - ОКРЕМА колонка (а не спільна колонка "Дата"). Людина+файл з
    КІЛЬКОМА розбіжними датами - ОДНА пара рядків із КІЛЬКОМА заповненими
    колонками-датами, а не окрема пара рядків на кожну дату."""
    output_path = tmp_path / "error_mis_statuses.xlsx"

    pmc.write_mismatch_report(
        [_record(dates={date(2026, 8, 1): ("РВЗ", 100), date(2026, 8, 2): ("РВЗ", 30)})],
        str(output_path),
    )

    wb = load_workbook(str(output_path))
    ws = wb["Розбіжності БЧС"]
    assert ws.cell(row=4, column=1).value is None  # заголовок + ОДНА пара рядків, нижче - текст командирам
    assert ws.cell(row=1, column=7).value == datetime(2026, 8, 1)
    assert ws.cell(row=1, column=8).value == datetime(2026, 8, 2)
    assert ws.cell(row=2, column=7).value == "РВЗ"
    assert ws.cell(row=3, column=7).value == 100
    assert ws.cell(row=2, column=8).value == "РВЗ"
    assert ws.cell(row=3, column=8).value == 30


def test_write_mismatch_report_appends_manual_entry_columns_after_the_dates(tmp_path):
    """Рішення користувача: "ПІДСТАВИ" і "ДАТА В СТАТУС
    СПЕЦКОНТИНГЕНТУ" - дві останні колонки, ПІСЛЯ всіх дат (немає джерела
    даних для них у проєкті - завжди лишаються порожніми, для РУЧНОГО
    заповнення)."""
    output_path = tmp_path / "error_mis_statuses.xlsx"

    pmc.write_mismatch_report(
        [_record(dates={date(2026, 8, 1): ("РВЗ", 100), date(2026, 8, 2): ("РВЗ", 30)})],
        str(output_path),
    )

    wb = load_workbook(str(output_path))
    ws = wb["Розбіжності БЧС"]
    assert len([cell for cell in ws[1] if cell.value is not None]) == 10  # 6 колонок-міток + 2 дати + 2 ручні
    assert ws.cell(row=1, column=9).value == "ПІДСТАВИ"
    assert ws.cell(row=1, column=10).value == "ДАТА В СТАТУС СПЕЦКОНТИНГЕНТУ"
    assert ws.cell(row=2, column=9).value is None
    assert ws.cell(row=2, column=10).value is None
    assert ws.cell(row=2, column=9).fill.fill_type is None
    merged = {str(rng) for rng in ws.merged_cells.ranges}
    assert "I2:I3" in merged
    assert "J2:J3" in merged


def test_write_mismatch_report_leaves_other_records_date_columns_blank(tmp_path):
    """Дата, розбіжна лише для ОДНОГО з кількох записів, - заповнена лише в
    ЙОГО рядку; в рядку іншого запису, де ЦІЄЇ розбіжності немає, колонка
    лишається порожньою (але з межею - див. test_write_mismatch_report_adds_
    borders_to_header_and_data_cells)."""
    output_path = tmp_path / "error_mis_statuses.xlsx"

    pmc.write_mismatch_report(
        [
            _record(dates={date(2026, 8, 1): ("РВЗ", 100)}),
            _record(
                file_name="файл2.xlsx", roster_pib_raw="ДРУГИЙ Другий Другий", file_pib_raw="ДРУГИЙ Другий Другий",
                dates={date(2026, 8, 2): ("РВЗ", 30)},
            ),
        ],
        str(output_path),
    )

    wb = load_workbook(str(output_path))
    ws = wb["Розбіжності БЧС"]
    assert ws.cell(row=1, column=7).value == datetime(2026, 8, 1)
    assert ws.cell(row=1, column=8).value == datetime(2026, 8, 2)
    assert ws.cell(row=2, column=7).value == "РВЗ"  # запис 1 - 01.08 заповнена
    assert ws.cell(row=2, column=8).value is None  # запис 1 - 02.08 його не стосується
    assert ws.cell(row=4, column=7).value is None  # запис 2 - 01.08 його не стосується
    assert ws.cell(row=4, column=8).value == "РВЗ"  # запис 2 - 02.08 заповнена


def test_write_mismatch_report_uses_placeholder_for_missing_label_values(tmp_path):
    """Порожнє (None) значення в ПОРІВНЮВАНІЙ колонці (напр. роcтер без
    колонки ЗВАННЯ) - показане як _EMPTY_PLACEHOLDER, а не як буквально
    порожня клітинка."""
    output_path = tmp_path / "error_mis_statuses.xlsx"

    pmc.write_mismatch_report([_record(roster_zvannya=None, file_zvannya=None)], str(output_path))

    wb = load_workbook(str(output_path))
    ws = wb["Розбіжності БЧС"]
    assert ws.cell(row=2, column=4).value == pmc._EMPTY_PLACEHOLDER


def test_write_mismatch_report_uses_placeholder_for_missing_pidrozdil(tmp_path):
    """Порожнє (None) значення з ОБОХ сторін (роcтер і файл ОБИДВА не подають
    Підрозділ) - однакове (збігається), тож об'єднана клітинка, показана як
    _EMPTY_PLACEHOLDER, а не буквально порожня."""
    output_path = tmp_path / "error_mis_statuses.xlsx"

    pmc.write_mismatch_report([_record(roster_pidrozdil=None, file_pidrozdil=None)], str(output_path))

    wb = load_workbook(str(output_path))
    ws = wb["Розбіжності БЧС"]
    assert ws.cell(row=2, column=2).value == pmc._EMPTY_PLACEHOLDER
    merged = {str(rng) for rng in ws.merged_cells.ranges}
    assert "B2:B3" in merged


def test_write_mismatch_report_splits_differing_pib(tmp_path):
    """Реальний випадок: ПІБ у файлі information_unit НЕ збігається з
    роcтеровим написанням (напр. друкарська помилка) - клітинка має
    розділитись на 2 значення, а не мовчки показати лише одне з них."""
    output_path = tmp_path / "error_mis_statuses.xlsx"

    pmc.write_mismatch_report(
        [_record(roster_pib_raw="ПЕРШИЙ Перший Перший", file_pib_raw="ПЕРШИЙ Перший Перека")],
        str(output_path),
    )

    wb = load_workbook(str(output_path))
    ws = wb["Розбіжності БЧС"]
    assert ws.cell(row=2, column=5).value == "ПЕРШИЙ Перший Перший"
    assert ws.cell(row=3, column=5).value == "ПЕРШИЙ Перший Перека"
    merged = {str(rng) for rng in ws.merged_cells.ranges}
    assert "E2:E3" not in merged


def test_write_mismatch_report_merges_pib_despite_cosmetic_whitespace_difference(tmp_path):
    """Зайвий пробіл (типова "бруднота" реальних даних) - НЕ справжня
    розбіжність, ПІБ все одно має об'єднатись."""
    output_path = tmp_path / "error_mis_statuses.xlsx"

    pmc.write_mismatch_report(
        [_record(roster_pib_raw="ПЕРШИЙ  Перший Перший", file_pib_raw="ПЕРШИЙ Перший Перший ")],
        str(output_path),
    )

    wb = load_workbook(str(output_path))
    ws = wb["Розбіжності БЧС"]
    merged = {str(rng) for rng in ws.merged_cells.ranges}
    assert "E2:E3" in merged


def test_write_mismatch_report_merges_equivalent_ppd_and_converted_number(tmp_path):
    """10 (вже застосована конвертація ППД -> 10, apply_payment_values) і
    текстовий статус "ППД" з файлу information_unit - ЕКВІВАЛЕНТНІ
    (PAYMENT_STATUS_CONVERSIONS з constants.py) - об'єднана клітинка, без заливки
    заливка, а не розбіжність, попри те, що самі значення текстово різні."""
    output_path = tmp_path / "error_mis_statuses.xlsx"

    pmc.write_mismatch_report([_record(dates={date(2026, 8, 1): (10, "ППД")})], str(output_path))

    wb = load_workbook(str(output_path))
    ws = wb["Розбіжності БЧС"]
    merged = {str(rng) for rng in ws.merged_cells.ranges}
    assert "G2:G3" in merged
    assert ws.cell(row=2, column=7).fill.fgColor.rgb == "00000000"


def test_write_mismatch_report_splits_the_two_kinds_of_transfer(tmp_path):
    """Рішення користувача: "ПРВДБ" (у підрозділи бригади) і
    "ПРВДВЧ" (в іншу в/ч) - різні статуси (різна виплата): у звіті - дві
    окремі жовті клітинки, а не об'єднана без заливки."""
    output_path = tmp_path / "error_mis_statuses.xlsx"

    pmc.write_mismatch_report([_record(dates={date(2026, 8, 1): ("ПРВДБ", "ПРВДВЧ")})], str(output_path))

    ws = load_workbook(str(output_path))["Розбіжності БЧС"]
    assert "G2:G3" not in {str(rng) for rng in ws.merged_cells.ranges}
    assert [ws.cell(row=r, column=7).value for r in (2, 3)] == ["ПРВДБ", "ПРВДВЧ"]


def test_write_mismatch_report_merges_matching_non_comparable_status(tmp_path):
    """Реальний випадок: дата, де ОБЛІК і файл
    погоджуються на непорівнюваному статусі (напр. "ВПСЗ") - має показуватись
    ЗЕЛЕНОЮ об'єднаною клітинкою, а не порожньою."""
    output_path = tmp_path / "error_mis_statuses.xlsx"

    pmc.write_mismatch_report([_record(dates={date(2026, 8, 1): ("ВПСЗ", "ВПСЗ")})], str(output_path))

    wb = load_workbook(str(output_path))
    ws = wb["Розбіжності БЧС"]
    merged = {str(rng) for rng in ws.merged_cells.ranges}
    assert "G2:G3" in merged
    assert ws.cell(row=2, column=7).value == "ВПСЗ"
    assert ws.cell(row=2, column=7).fill.fgColor.rgb == "00000000"


def test_write_mismatch_report_splits_differing_pidrozdil(tmp_path):
    """Рішення користувача: Підрозділ ТЕЖ звіряється, як і
    Посада/Звання/ПІБ: різні значення роcтера й файлу - 2 окремих значення
    (по одному на рядок), а не мовчки лише роcтерове."""
    output_path = tmp_path / "error_mis_statuses.xlsx"

    pmc.write_mismatch_report([_record(roster_pidrozdil="підрозділ 1", file_pidrozdil="підрозділ 2")], str(output_path))

    wb = load_workbook(str(output_path))
    ws = wb["Розбіжності БЧС"]
    assert ws.cell(row=2, column=2).value == "підрозділ 1"
    assert ws.cell(row=3, column=2).value == "підрозділ 2"
    merged = {str(rng) for rng in ws.merged_cells.ranges}
    assert "B2:B3" not in merged  # Підрозділ відрізняється - НЕ об'єднана
    assert "C2:C3" in merged  # Посада все ще збігається - об'єднана


def test_write_mismatch_report_splits_differing_posada_but_merges_matching_zvannya(tmp_path):
    output_path = tmp_path / "error_mis_statuses.xlsx"

    pmc.write_mismatch_report([_record(roster_posada="Посада1", file_posada="Посада2")], str(output_path))

    wb = load_workbook(str(output_path))
    ws = wb["Розбіжності БЧС"]
    assert ws.cell(row=2, column=3).value == "Посада1"
    assert ws.cell(row=3, column=3).value == "Посада2"
    merged = {str(rng) for rng in ws.merged_cells.ranges}
    assert "C2:C3" not in merged  # Посада відрізняється - НЕ об'єднана
    assert "D2:D3" in merged  # Звання все ще збігається - об'єднана


def test_write_mismatch_report_multiple_records_use_separate_row_pairs(tmp_path):
    records = [
        _record(),
        _record(
            file_name="файл2.xlsx", roster_pib_raw="ДРУГИЙ Другий Другий", file_pib_raw="ДРУГИЙ Другий Другий",
            roster_pidrozdil="підрозділ 2", file_pidrozdil="підрозділ 2",
            roster_posada="Посада2", file_posada="Посада2",
            roster_zvannya="матрос", file_zvannya="матрос",
            dates={date(2026, 8, 2): ("РВЗ", 30)},
        ),
    ]
    output_path = tmp_path / "error_mis_statuses.xlsx"

    pmc.write_mismatch_report(records, str(output_path))

    wb = load_workbook(str(output_path))
    ws = wb["Розбіжності БЧС"]
    assert ws.cell(row=4, column=1).value == "ОБЛІК для виплат (за рапортами)"
    assert ws.cell(row=5, column=1).value == "файл2.xlsx"
    assert ws.cell(row=4, column=5).value == "ДРУГИЙ Другий Другий"


def test_write_mismatch_report_leaves_matching_cell_plain_and_marks_mismatching_yellow(tmp_path):
    output_path = tmp_path / "error_mis_statuses.xlsx"

    pmc.write_mismatch_report([_record(roster_posada="Посада1", file_posada="Посада2")], str(output_path))

    wb = load_workbook(str(output_path))
    ws = wb["Розбіжності БЧС"]
    # Посада (col 3) відрізняється - жовтий.
    assert ws.cell(row=2, column=3).fill.fgColor.rgb == "FFF4CCCC"
    assert ws.cell(row=3, column=3).fill.fgColor.rgb == "FFF4CCCC"
    # Дата (col 7) - розбіжна за побудовою (інакше не потрапила б у звіт) - жовта.
    assert ws.cell(row=2, column=7).fill.fgColor.rgb == "FFF4CCCC"
    assert ws.cell(row=3, column=7).fill.fgColor.rgb == "FFF4CCCC"
    # "Назва файлу" - не порівнюване значення, без заливки.
    assert ws.cell(row=2, column=1).fill.fill_type is None
    # Підрозділ (col 2) збігається за замовчуванням у _record() - без заливки.
    assert ws.cell(row=2, column=2).fill.fgColor.rgb == "00000000"


def test_write_mismatch_report_body_uses_times_new_roman_14pt(tmp_path):
    output_path = tmp_path / "error_mis_statuses.xlsx"

    pmc.write_mismatch_report([_record()], str(output_path))

    wb = load_workbook(str(output_path))
    ws = wb["Розбіжності БЧС"]
    body_font = ws.cell(row=2, column=1).font
    assert body_font.name == "Times New Roman"
    assert body_font.size == 14


def test_write_mismatch_report_header_looks_like_oblik_file(tmp_path):
    """Рішення користувача: заголовок error_mis_statuses.xlsx
    має мати той самий вигляд, що й заголовок ОБЛІК.xlsx (resources/
    ОБЛІК.xlsx: Bahnschrift Light SemiCondensed 14 жирний білий текст на
    темно-бірюзовій заливці FF035C6B), а не довільний стиль."""
    output_path = tmp_path / "error_mis_statuses.xlsx"

    pmc.write_mismatch_report([_record()], str(output_path))

    wb = load_workbook(str(output_path))
    ws = wb["Розбіжності БЧС"]
    header_font = ws.cell(row=1, column=1).font
    assert header_font.name == "Bahnschrift Light SemiCondensed"
    assert header_font.size == 14
    assert header_font.bold is True
    assert header_font.color.rgb == "FFFFFFFF"
    assert ws.cell(row=1, column=1).fill.fgColor.rgb == "FF035C6B"


def test_write_mismatch_report_wraps_permission_error_with_a_friendly_message(tmp_path, monkeypatch):
    """Реальний випадок: error_mis_statuses.xlsx уже відкритий у Excel -
    wb.save() падає з PermissionError - обгортаємо зрозумілим повідомленням
    українською, той самий підхід, що й Timesheet.save (content/oblik_timesheet.py)."""
    output_path = tmp_path / "error_mis_statuses.xlsx"

    from openpyxl import Workbook as _Workbook

    def _raise(self, *args, **kwargs):
        raise PermissionError("[WinError 32] заблоковано іншою програмою")

    monkeypatch.setattr(_Workbook, "save", _raise)

    with pytest.raises(PermissionError, match="Закрийте його"):
        pmc.write_mismatch_report([_record()], str(output_path))


def test_write_mismatch_report_with_no_records_does_not_create_a_file(tmp_path):
    """Рішення користувача: немає сенсу створювати файл лише із
    заголовком, коли розповідати нема про що."""
    output_path = tmp_path / "error_mis_statuses.xlsx"

    result_path = pmc.write_mismatch_report([], str(output_path))

    assert result_path is None
    assert not output_path.exists()


def test_write_mismatch_report_adds_borders_to_header_and_data_cells(tmp_path):
    output_path = tmp_path / "error_mis_statuses.xlsx"

    pmc.write_mismatch_report([_record()], str(output_path))

    wb = load_workbook(str(output_path))
    ws = wb["Розбіжності БЧС"]
    for row in (1, 2, 3):
        for col_idx in range(1, 9):  # 5 колонок-міток + 1 дата + 2 колонки для ручного заповнення
            cell = ws.cell(row=row, column=col_idx)
            assert cell.border.left.style == "thin"
            assert cell.border.right.style == "thin"
            assert cell.border.bottom.style == "thin"
            # top - лише для рядка 1 (заголовок) і рядка 2 (row_a, "якір"
            # об'єднаного діапазону) - openpyxl очищує top другого рядка
            # об'єднання (внутрішній шов) при збереженні, це очікувано і не
            # впливає на візуальний вигляд (Excel не малює внутрішні лінії
            # всередині об'єднаної клітинки).
            if row != 3:
                assert cell.border.top.style == "thin"


def test_write_mismatch_report_does_not_wrap_body_text(tmp_path):
    """Рішення користувача: текст ДАНИХ (не заголовка) НЕ
    переноситься в кілька рядків (раніше через wrap_text=True + мала висота
    рядка текст "накладався" на сусідній рядок і ставав нечитабельним).
    Заголовок - wrap_text=True (той самий вигляд, що й в ОБЛІК.xlsx, короткі
    підписи колонок - переносу там не станеться)."""
    output_path = tmp_path / "error_mis_statuses.xlsx"

    pmc.write_mismatch_report([_record()], str(output_path))

    wb = load_workbook(str(output_path))
    ws = wb["Розбіжності БЧС"]
    # wrap_text=False - той самий default, що й Alignment() - openpyxl не
    # серіалізує його явно, тож при читанні назад це None, а не False.
    assert not ws.cell(row=2, column=1).alignment.wrap_text


def _message_record(**overrides):
    record = {
        "file_name": "БЧС 1 АБВ 27.10.xlsx", "roster_pib_raw": "ПЕРШИЙ Перший Перший",
        "file_pib_raw": "ПЕРШИЙ Перший Перший", "roster_pidrozdil": "1 абв", "file_pidrozdil": "1 абв",
        "roster_posada": "Посада1", "file_posada": "Посада1", "roster_zvannya": "сержант", "file_zvannya": "сержант",
        "dates": {date(2026, 10, 26): (100, 100)},
    }
    record.update(overrides)
    return record


def test_mismatch_message_follows_the_users_sample(monkeypatch):
    """Рішення користувача: текст за його зразком: заголовок,
    групи за підрозділом (чий файл; у порядку звіту, між групами - порожній
    рядок), "<підрозділ> <ПІБ> - <що>: <як у ОБЛІК>", наступне - з
    табуляцією; розбіжні дні поспіль з тим самим значенням - один проміжок;
    "немає в жодному файлі" / "не знайдено в ОБЛІК" / інше написання ПІБ."""
    from content import bchs_subdivisions
    monkeypatch.setattr(pmc, "file_subdivision",
                        lambda name: bchs_subdivisions.file_subdivision(name, ("1 абв", "2 абв")))
    records = [
        _message_record(file_posada="Посада9"),
        _message_record(file_name="БЧС.2АБВ 27.10.2026.xlsx", roster_pib_raw="ДРУГИЙ Другий Другий",
                        file_pib_raw="ДРУГИЙ Другий Другий", roster_pidrozdil="2 абв", file_pidrozdil="2 абв",
                        file_posada="", file_zvannya="матрос"),
        _message_record(file_name="БЧС.2АБВ 27.10.2026.xlsx", roster_pib_raw="ТРЕТІЙ Третій Третій",
                        file_pib_raw="ТРЕТІЙ Третій Третій", roster_pidrozdil="2 абв", dates={
                            date(2026, 10, 26): ("Навч", "ВД"), date(2026, 10, 27): ("Навч", "ВД"),
                            date(2026, 10, 28): ("ВД", "ВД"), date(2026, 10, 30): ("Навч", "ВД"),
                        }),
        _message_record(file_name=pmc._NOT_IN_FILES_LABEL, roster_pib_raw="ЧЕТВЕРТИЙ Четвертий Четвертий",
                        roster_pidrozdil="1 АБВ", dates={date(2026, 10, 26): (100, None)}),
        _message_record(file_name="БЧС 3 ВГ.xlsx", roster_pib_raw=pmc._NOT_IN_ROSTER_LABEL,
                        file_pib_raw="П'ЯТИЙ П'ятий П'ятий", file_pidrozdil="3 вг"),
        _message_record(roster_pib_raw="ШОСТИЙ Шостий Шостий", file_pib_raw="ШОСТИЙ Шостий Шостийович"),
        _message_record(roster_pib_raw="СЬОМИЙ Сьомий Сьомий", file_pib_raw="СЬОМИЙ Сьомий Сьомий"),  # усе збігається
    ]

    assert pmc.mismatch_message(records) == (
        "Командири підрозділів нижчевказаних виправте табель в своїх файлах БЧС для військовослужбовців:\n"
        "1 абв ПЕРШИЙ Перший Перший - Посада: Посада1\n"
        "1 абв ЧЕТВЕРТИЙ Четвертий Четвертий - немає у файлі БЧС підрозділу, посада: Посада1, звання: сержант, "
        "з 26.10.2026 статус повинен бути РВЗ\n"
        "1 абв ШОСТИЙ Шостий Шостийович - неправильне по батькові, має бути: Шостий\n"
        "\n"
        "2 абв ДРУГИЙ Другий Другий - Посада: Посада1\n"
        "\tЗвання: сержант\n"
        "2 абв ТРЕТІЙ Третій Третій - 26.10.2026-27.10.2026 статус має бути (Навч)\n"
        "\t30.10.2026 статус має бути (Навч)\n"
        "\n"
        "3 вг П'ЯТИЙ П'ятий П'ятий - ПІБ не знайдено в ОБЛІК - перевірте написання\n"
    )
    assert pmc.mismatch_message([_message_record()]) == ""


def test_message_for_a_person_missing_from_the_file_says_how_to_add_them():
    """Рішення користувача (реальний випадок: у ОБЛІК людина з 28.11 "Ррез",
    у файлі БЧС підрозділу її немає): командир має знати, кого й як внести -
    посада, звання (без зайвих пробілів) і статус з першої дати, у написанні
    таблиці статусів ("РРез"). Статус змінюється - далі "з <дата> - <статус>";
    порожні посада чи звання й дати без статусу не пишуться."""
    missing = _message_record(file_name=pmc._NOT_IN_FILES_LABEL, roster_pidrozdil="сигма",
                              roster_posada="Розвідник-далекомірник", roster_zvannya="солдат ",
                              dates={date(2026, 11, 28): ("Ррез", None), date(2026, 11, 29): ("Ррез", None)})
    changing = _message_record(file_name=pmc._NOT_IN_FILES_LABEL, roster_pib_raw="ДРУГИЙ Другий Другий",
                               roster_pidrozdil="сигма", roster_posada=None, roster_zvannya="матрос",
                               dates={date(2026, 11, 27): ("Ррез", None), date(2026, 11, 28): (100, None),
                                      date(2026, 11, 29): (100, None)})
    without_dates = _message_record(file_name=pmc._NOT_IN_FILES_LABEL, roster_pib_raw="ТРЕТІЙ Третій Третій",
                                    roster_pidrozdil="сигма", dates={})

    assert pmc.mismatch_message([missing, changing, without_dates]) == (
        "Командири підрозділів нижчевказаних виправте табель в своїх файлах БЧС для військовослужбовців:\n"
        "сигма ПЕРШИЙ Перший Перший - немає у файлі БЧС підрозділу, посада: Розвідник-далекомірник, "
        "звання: солдат, з 28.11.2026 статус повинен бути РРез\n"
        "сигма ДРУГИЙ Другий Другий - немає у файлі БЧС підрозділу, звання: матрос, "
        "з 27.11.2026 статус повинен бути РРез, з 28.11.2026 - РВЗ\n"
        "сигма ТРЕТІЙ Третій Третій - немає у файлі БЧС підрозділу, посада: Посада1, звання: сержант\n"
    )


def test_message_for_a_person_missing_from_the_file_names_the_status_behind_10():
    """Рішення користувача (реальний випадок: "з 29.11.2026 статус повинен
    бути 10", а в ОБЛІК по стройовій - ППД): статус - як у
    error_mis_statuses.xlsx, тобто той, що стоїть за 10. Невідомо, що за 10
    (немає рапортів), - лишається число."""
    behind = _message_record(file_name=pmc._NOT_IN_FILES_LABEL, roster_pidrozdil="лямбда",
                             roster_posada="Старший оператор", roster_zvannya="рекрут",
                             dates={date(2026, 11, 29): (10, None), date(2026, 11, 30): (10, None)},
                             roster_statuses={date(2026, 11, 29): "ППД", date(2026, 11, 30): "ППД"})
    unknown = _message_record(file_name=pmc._NOT_IN_FILES_LABEL, roster_pib_raw="ДРУГИЙ Другий Другий",
                              roster_pidrozdil="лямбда", dates={date(2026, 11, 29): (10, None)})

    assert pmc.mismatch_message([behind, unknown]).splitlines()[1:] == [
        "лямбда ПЕРШИЙ Перший Перший - немає у файлі БЧС підрозділу, посада: Старший оператор, звання: рекрут, "
        "з 29.11.2026 статус повинен бути ППД",
        "лямбда ДРУГИЙ Другий Другий - немає у файлі БЧС підрозділу, посада: Посада1, звання: сержант, "
        "з 29.11.2026 статус повинен бути 10",
    ]


def test_message_for_a_misspelled_name_says_the_pib_is_wrong_without_false_rvz_days():
    """Реальний випадок: у файлі 2 каппа по батькові з опискою, людину зіставлено
    з ОБЛІК лише за Прізвищем та Ім'ям, і РВЗ в ОБЛІК лишився незаміненим.
    Командиру йшло "ПІБ: ..." і "статус має бути (РВЗ)" за весь місяць, хоча 170
    у файлі правильне - виправити треба лише ПІБ. Справжні розбіжності статусу
    (ВП в ОБЛІК проти 170, РВЗ проти ВП у файлі) лишаються."""
    record = _message_record(
        roster_pib_raw="ПЕРШИЙ Перший Перший", file_pib_raw="ПЕРШИЙ Перший Першийович",
        dates={
            date(2026, 10, 31): ("РВЗ", 170), date(2026, 11, 1): ("РВЗ", 170),
            date(2026, 11, 2): ("ВП", 170), date(2026, 11, 3): ("РВЗ", "ВП"),
        },
    )

    _subdivision, pib, issues = pmc._message_entry(record)

    assert pib == "ПЕРШИЙ Перший Першийович"
    assert issues == [
        "неправильне по батькові, має бути: Перший",
        "02.11.2026 статус має бути (ВП)",
        "03.11.2026 статус має бути (РВЗ)",
    ]
    # Коли ПІБ збігається, РВЗ проти числа - як і раніше, розбіжність.
    assert pmc._message_entry(_message_record(dates={date(2026, 11, 1): ("РВЗ", 170)}))[2] == [
        "01.11.2026 статус має бути (РВЗ)",
    ]


@pytest.mark.parametrize("file_pib, issue", [
    ("ПЕРШИЙ Другий Третийович", "неправильне по батькові, має бути: Третійович"),
    ("ПЕРШІЙ Другий Третійович", "неправильне прізвище, має бути: ПЕРШИЙ"),
    ("ПЕРШИЙ Друґий Третійович", "неправильне ім'я, має бути: Другий"),
    ("ПЕРШИЙ Друґий Третийович", "неправильні ім'я та по батькові, має бути: ПЕРШИЙ Другий Третійович"),
    ("ПЕРШІЙ Другий Третийович", "неправильні прізвище та по батькові, має бути: ПЕРШИЙ Другий Третійович"),
    ("ПЕРШІЙ Друґий Третийович", "неправильне ПІБ, має бути: ПЕРШИЙ Другий Третійович"),
    ("ПЕРШИЙ Другий", "неправильне ПІБ, має бути: ПЕРШИЙ Другий Третійович"),
], ids=["patronymic", "surname", "name", "name-and-patronymic", "surname-and-patronymic", "all", "no-patronymic"])
def test_message_names_the_part_of_the_pib_that_is_wrong(file_pib, issue):
    """Реальний випадок 25.12.2026: "неправильне ПІБ, має бути: <усе ПІБ>",
    хоча неправильне лише по батькові - одна літера, яку командир мусив
    шукати сам."""
    record = _message_record(roster_pib_raw="ПЕРШИЙ Другий  Третійович", file_pib_raw=file_pib)

    assert pmc._message_entry(record)[1:] == (file_pib, [issue])


@pytest.mark.parametrize("roster_pib, file_pib, issue", [
    ("ПЕРШИЙ В'ячеслав Першийович", "ПЕРШИЙ В' ячеслав Першович", "неправильне по батькові, має бути: Першийович"),
    ("ПЕРШИЙ Другий Третій огли", "ПЕРШИЙ Другий Третій кизи", "неправильне по батькові, має бути: Третій огли"),
], ids=["space-after-apostrophe", "patronymic-of-two-words"])
def test_parts_of_the_pib_are_told_apart_in_unusual_names(roster_pib, file_pib, issue):
    assert pmc._wrong_pib_issue(roster_pib, file_pib) == issue


def test_message_under_the_table_is_there_only_when_there_is_something_to_say(tmp_path):
    path = str(tmp_path / "mis_match.xlsx")

    def lines():
        ws = load_workbook(path)["Розбіжності БЧС"]
        return [ws.cell(row=row, column=1).value or "" for row in range(1, ws.max_row + 1)]

    pmc.write_mismatch_report([_message_record()], path)
    assert MESSAGE_TITLE not in lines()
    pmc.write_mismatch_report([_message_record(file_zvannya="матрос")], path)
    assert MESSAGE_TITLE in lines() and lines()[-1].endswith("- Звання: сержант")


def test_find_mismatches_reports_a_name_spelled_without_the_apostrophe(tmp_path):
    """Рішення користувача: файл БЧС пише ПІБ без апострофа, а
    ОБЛІК - з ним (статуси, посада, звання збігаються) - людину зіставлено, а
    сама різниця написання - у звіті (ПІБ жовтим) і в повідомленні
    командирам ("неправильне ...", тут - усі три частини ПІБ). Інший вид
    апострофа - не різниця."""
    path = _write_roster(tmp_path / "ОБЛІК.xlsx", [
        ["Посада1", "сержант", "П'ЯТИЙ П'ятий П'ятий", "РВЗ", "РВЗ", "РВЗ"],
    ])
    roster = Timesheet(path, "Табель")
    person = normalize_name("П'ЯТИЙ П'ятий П'ятий")
    for file_pib, expected_count in (("П’ЯТИЙ П’ятий П’ятий", 0), ("ПЯТИЙ Пятий Пятий", 1)):
        snapshot = {(person, date(2026, 8, 1)): [("файл1.xlsx", file_pib, None, "Посада1", "сержант", "РВЗ")]}

        records = _find_mismatches(roster, snapshot)

        assert len(records) == expected_count
    assert pmc.mismatch_message(records).splitlines()[1] == (
        "— ПЯТИЙ Пятий Пятий - неправильне ПІБ, має бути: П'ЯТИЙ П'ятий П'ятий"
    )
    report = str(tmp_path / "error_mis_statuses.xlsx")
    pmc.write_mismatch_report(records, report)
    ws = load_workbook(report)["Розбіжності БЧС"]
    assert [ws.cell(row=row, column=5).value for row in (2, 3)] == ["П'ЯТИЙ П'ятий П'ятий", "ПЯТИЙ Пятий Пятий"]


def test_labels_missing_from_the_roster_are_not_compared():
    assert pmc._labels_differ({}, {}, "рота.xlsx", {}) is False


def test_status_behind_a_payment_number_is_shown_instead_of_the_number(tmp_path):
    """Рішення користувача, реальний випадок: у рапорті ППД, ОБЛІК для виплат
    записує 10, а підрозділ подав 100 (у файлі ФАКТИЧНО РВЗ). 10 і 100 - лише
    види оплати: жовта клітинка звіту - "ППД" проти "РВЗ", повідомлення
    командиру - "ППД", а клітинка ОБЛІК лишається 10. Число без статусу за ним
    (вписане вручну) показується як є."""
    from content.oblik_timesheet import apply_payment_values

    timesheet = Timesheet(_write_roster(tmp_path / "ОБЛІК.xlsx", [
        ["Посада1", "сержант", "ПЕРШИЙ Перший Перший", "ППД", "ППД", "ППД"],
        ["Посада2", "матрос", "ДРУГИЙ Другий Другий", 10, 10, 10],
    ]), "Табель")
    entry = lambda name, value: iur.SnapshotEntry("файл1.xlsx", name, None, None, None, value)
    first, second = "ПЕРШИЙ Перший Перший", "ДРУГИЙ Другий Другий"
    snapshot = {
        (normalize_name(first), date(2026, 8, 1)): [entry(first, 10)],
        (normalize_name(first), date(2026, 8, 2)): [entry(first, 100)],
        (normalize_name(second), date(2026, 8, 2)): [entry(second, 30)],
    }
    apply_payment_values(timesheet, iur.snapshot_values(snapshot))

    records = _find_mismatches(timesheet, snapshot)
    report_path = str(tmp_path / "report.xlsx")
    pmc.write_mismatch_report(records, report_path)

    assert timesheet.ws.cell(row=2, column=6).value == 10
    assert records[0]["dates"] == {date(2026, 8, 1): (10, 10), date(2026, 8, 2): (10, 100)}
    ws = load_workbook(report_path)["Розбіжності БЧС"]
    assert ws.cell(row=2, column=7).value == 10  # збіг: обидві сторони кажуть 10
    assert (ws.cell(row=2, column=8).value, ws.cell(row=3, column=8).value) == ("ППД", "РВЗ")
    assert (ws.cell(row=4, column=8).value, ws.cell(row=5, column=8).value) == (10, "РВЗ")
    message = pmc.mismatch_message(records)
    assert "02.08.2026 статус має бути (ППД)" in message
    assert "02.08.2026 статус має бути (10)" in message  # ДРУГИЙ: за числом статусу немає


@pytest.mark.parametrize("final_value, file_value, shown", [
    ("ВД", 170, ("ВД", "РВЗ")),      # 170 - теж вид оплати людини на РВЗ
    (100, "ВД", ("РВЗ", "ВД")),      # і з боку ОБЛІК
    (100, 30, (100, 30)),            # обидві сторони РВЗ: різниця саме у виді оплати
    ("РВЗ", 100, ("РВЗ", 100)),
    ("ВП", 10, ("ВП", 10)),          # 10 - не вид оплати РВЗ
])
def test_mismatch_display_shows_statuses_but_keeps_numbers_when_only_the_payment_differs(final_value, file_value, shown):
    assert pmc._mismatch_display({}, date(2026, 8, 1), final_value, file_value) == shown


@pytest.mark.parametrize("roster_spelling", ["РТГр", "РТГР", "Ртгр"])
def test_rtgr_in_oblik_is_compared_with_what_the_unit_submits(tmp_path, roster_spelling):
    """Рішення користувача: людина за рапортами в РТГр, а підрозділ подає
    виплату - це розбіжність. Написання статусу не важить: новоприбулій людині
    він береться прямо з файлу БЧС, де буває "РТГР"."""
    timesheet = Timesheet(_write_roster(tmp_path / "ОБЛІК.xlsx", [
        ["Посада1", "сержант", "ПЕРШИЙ Перший Перший", roster_spelling, roster_spelling, roster_spelling],
    ]), "Табель")
    snapshot = {(normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 8, 2)): [
        ("файл1.xlsx", "ПЕРШИЙ Перший Перший", None, "Посада1", "сержант", 30),
    ]}

    records = _find_mismatches(timesheet, snapshot)

    assert [record["dates"] for record in records] == [{date(2026, 8, 2): (roster_spelling, 30)}]


@pytest.mark.parametrize("file_spelling", ["РТГр", "РТГР", "ртгр", " РТГр "])
def test_rtgr_in_oblik_and_in_the_file_is_not_a_mismatch(tmp_path, file_spelling):
    timesheet = Timesheet(_write_roster(tmp_path / "ОБЛІК.xlsx", [
        ["Посада1", "сержант", "ПЕРШИЙ Перший Перший", "РТГр", "РТГр", "РТГр"],
    ]), "Табель")
    snapshot = {(normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 8, 2)): [
        ("файл1.xlsx", "ПЕРШИЙ Перший Перший", None, "Посада1", "сержант", file_spelling),
    ]}

    assert _find_mismatches(timesheet, snapshot) == []


def test_unit_saying_rtgr_while_oblik_has_a_payment_is_a_mismatch(tmp_path):
    """Дзеркальний випадок: за рапортами людина вже не в РТГр (у ОБЛІК 100), а
    підрозділ далі подає "РТГР"."""
    timesheet = Timesheet(_write_roster(tmp_path / "ОБЛІК.xlsx", [
        ["Посада1", "сержант", "ПЕРШИЙ Перший Перший", 100, 100, 100],
    ]), "Табель")
    snapshot = {(normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 8, 2)): [
        ("файл1.xlsx", "ПЕРШИЙ Перший Перший", None, "Посада1", "сержант", "РТГР"),
    ]}

    records = _find_mismatches(timesheet, snapshot)

    assert [record["dates"] for record in records] == [{date(2026, 8, 2): (100, "РТГР")}]


def test_szch_stays_outside_the_comparison(tmp_path):
    """Рішення користувача лишається: людина в СЗЧ не потрапляє у звіт, хоч би
    що подав файл. РТГр у список порівнюваних додано, а СЗЧ - ні."""
    timesheet = Timesheet(_write_roster(tmp_path / "ОБЛІК.xlsx", [
        ["Посада1", "сержант", "ПЕРШИЙ Перший Перший", "СЗЧ", "СЗЧ", "СЗЧ"],
    ]), "Табель")
    snapshot = {(normalize_name("ПЕРШИЙ Перший Перший"), date(2026, 8, 2)): [
        ("файл1.xlsx", "ПЕРШИЙ Перший Перший", None, "Посада1", "сержант", 100),
    ]}

    assert _find_mismatches(timesheet, snapshot) == []


def test_message_says_in_words_that_there_should_be_no_status():
    """Порожньо в ОБЛІК - не "статус має бути (—)" чи "статус повинен бути —",
    а словами (прохання користувача 29.12.2026)."""
    empty = _message_record(dates={date(2026, 12, 13): (None, "РВЗ")})
    missing = _message_record(file_name=pmc._NOT_IN_FILES_LABEL, roster_pib_raw="ДРУГИЙ Другий Другий",
                              roster_zvannya="", dates={date(2026, 12, 12): ("РВЗ", None),
                                                        date(2026, 12, 13): (None, None)})
    no_posada = _message_record(roster_pib_raw="ТРЕТІЙ Третій Третій", file_pib_raw="ТРЕТІЙ Третій Третій",
                                roster_posada=None)

    assert pmc.mismatch_message([empty, missing, no_posada]).splitlines()[1:] == [
        "1 абв ПЕРШИЙ Перший Перший - 13.12.2026 статусу не має бути",
        "1 абв ДРУГИЙ Другий Другий - немає у файлі БЧС підрозділу, посада: Посада1, "
        "з 12.12.2026 статус повинен бути РВЗ, з 13.12.2026 - статусу не має бути",
        "1 абв ТРЕТІЙ Третій Третій - Посада: в обліку не вказано",
    ]
