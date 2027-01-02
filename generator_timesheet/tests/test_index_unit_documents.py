"""Що друкує index про рапорти й відомості підрозділів (вигадані підрозділи).

Рішення користувача 15.12.2026: без рядків про хід ("Читаю рапорт/відомість
...", "Signal: визначаю вид документа ..."); рапорт подають усі підрозділи -
скільки з усіх його надали, а від кого ще немає - одним синім рядком (до
28.12.2026 - рядок на кожен підрозділ); немає відомості -
отже, ніхто з підрозділу не на РОП/ВОП/ТОТ/ТМП, тож про відсутні відомості
нічого не друкується; розбіжності відомостей і люди, яких немає ні в ОБЛІК,
ні в БЧС, - лише на аркуші "Відомості підрозділів".

18.12.2026: аркуші - лише з розбіжностями; людей, яких немає ні в ОБЛІК,
ні в БЧС, показувати чи ні - галочка на початку.

25.12.2026: усе, що друкують ці дві звірки, - фіолетовим (не червоним,
зеленим, сірим, синім чи жовтим), щоб їх було видно серед решти рядків.

29.12.2026: окремого файлу повідомлень командирам немає - тексти під
таблицями аркушів mis_match.xlsx."""

import os
import time
from datetime import date
from types import SimpleNamespace

import pytest
from colorama import Fore, Style

import index
from content import bchs_subdivisions
from content.signal_reports import SyncResult
from utils import run_report
from utils.logging_utils import PURPLE
from content.signal_unit_files import UnitFilesResult
from content.unit_documents import REPORT_KIND, SCHEDULE_KIND
from content.unit_report_checker import MISSING_IN_UNIT, UnitReportCheck
from content.unit_schedule_checker import UnitScheduleCheck

DAY = date(2026, 12, 15)


@pytest.fixture(autouse=True)
def mismatch_report(monkeypatch, tmp_path):
    """mis_match.xlsx - у тимчасовій теці. Інакше звірка без розбіжностей
    прибирала свій аркуш зі справжнього output/mis_match.xlsx користувача
    (реальний випадок 22.12.2026: зник аркуш "Відомості підрозділів")."""
    path = str(tmp_path / "output" / "mis_match.xlsx")
    monkeypatch.setattr(index, "MISMATCH_REPORT_FILE_NAME", path)
    return path


@pytest.fixture(autouse=True)
def ocr_cache(monkeypatch, tmp_path):
    """Кеш розпізнавання - у тимчасовій теці, а не в справжніх resources."""
    cache = str(tmp_path / ".ocr")
    monkeypatch.setattr(index, "OCR_CACHE_DIR", cache)
    return cache


def test_fetch_prints_reports_of_all_units_but_not_missing_statements(monkeypatch, capsys, ocr_cache):
    result = UnitFilesResult(saved={REPORT_KIND: [("Альфа", "Альфа рапорт.pdf"), (None, "фото 10-30.pdf")],
                                    SCHEDULE_KIND: [("Альфа", "Альфа відомість.pdf")]},
                             late={REPORT_KIND: [("Альфа", "Альфа рапорт.pdf", date(2026, 12, 16)),
                                                 (None, "фото 10-30.pdf", date(2026, 12, 17))]},
                             missing=["Браво", "Чарлі"])
    def fetch(_day, _report_root, _schedule_root, progress, cache_dir):
        assert cache_dir == ocr_cache  # постійний кеш: повторний запуск дня не розпізнає вдруге
        progress(1, 2, 5.0)  # рядок ходу - лише в консолі, у лозі його немає
        return result

    monkeypatch.setattr(index, "fetch_unit_documents", fetch)

    index._fetch_unit_documents(DAY)

    lines = capsys.readouterr().out.strip().splitlines()
    assert len(lines) == 3
    assert ("Завантажено рапортів підрозділів за 15.12.2026: 1 з 3. Ще 1 - підрозділ не визначено: "
            "фото 10-30.pdf. Надіслано пізніше: АЛЬФА - 16.12, фото 10-30.pdf - 17.12.") in lines[0]
    assert lines[1].startswith(f"{Fore.LIGHTBLUE_EX}Ще немає рапортів підрозділів (2): БРАВО, ЧАРЛІ.")
    assert "Завантажено відомостей підрозділів за 15.12.2026: 1." in lines[2] and "пізніше" not in lines[2]


def test_missing_bchs_files_are_one_blue_line(monkeypatch, capsys):
    monkeypatch.setattr(index, "clear_information_unit_directory", lambda *_args: None)
    monkeypatch.setattr(index, "fetch_bchs_files", lambda _day, _folder, earlier: ["Альфа БЧС.xlsx"])
    monkeypatch.setattr(index, "missing_subdivisions", lambda _files: ["Браво", "Чарлі"])

    index._fetch_bchs_files(DAY)

    done, waiting = capsys.readouterr().out.splitlines()
    assert done.startswith(f"{Fore.GREEN}Завантажено файлів БЧС за 15.12.2026: 1.")
    assert waiting.startswith(f"{Fore.LIGHTBLUE_EX}Ще немає файлів БЧС (2): БРАВО, ЧАРЛІ.")


def test_files_not_sent_yet_are_asked_for_in_the_summary(monkeypatch, capsys):
    """Чого в Signal ще немає - у розділі "Попросіть інших"; отримане - в
    "Зроблено" (прохання користувача 28.12.2026)."""
    monkeypatch.setattr(index, "clear_information_unit_directory", lambda *_args: None)
    monkeypatch.setattr(index, "fetch_bchs_files", lambda _day, _folder, earlier: ["Альфа БЧС.xlsx"])
    monkeypatch.setattr(index, "missing_subdivisions", lambda _files: ["Браво", "Чарлі"])
    monkeypatch.setattr(index, "sync_reports_and_schedules", lambda today: [
        SyncResult("рапорти", "щоденного рапорту", missing=[(DAY, "15.12.2026 - щоденний рапорт.docx")])])
    report = run_report.RunReport()

    with run_report.collecting(report):
        index._fetch_files(DAY, [index.FETCH_REPORTS, index.FETCH_BCHS])

    assert [item.text for item in report.section(run_report.DONE)] == ["Завантажено файлів БЧС за 15.12.2026: 1."]
    asked = report.section(run_report.THEIRS)
    assert [item.text for item in asked] == [
        f"Ще не надіслали в групу «{index.REPORTS_SIGNAL_GROUP_NAME}» щоденного рапорту",
        "Ще не надіслали файлів БЧС (2): БРАВО, ЧАРЛІ",
    ]
    assert asked[0].lines == ("за 15.12.2026 - 15.12.2026 - щоденний рапорт.docx",)
    assert capsys.readouterr().out.count("\n") == 1  # лише крок "Отримую файли з Signal..."


def test_earlier_bchs_files_are_named_in_the_summary(monkeypatch, capsys):
    """Від кого файлу за дату ще немає, а дані взято з попереднього, - це
    видно в підсумку разом із днем того файлу (29.12.2026)."""
    def fetch(_day, _folder, earlier):
        earlier.update({"Дельта БЧС 12.12.xlsx": date(2026, 12, 12), "Браво БЧС 14.12.xlsx": date(2026, 12, 14),
                        "Чарлі БЧС 14.12.xlsx": date(2026, 12, 14)})
        return ["Альфа БЧС.xlsx", *earlier]

    subdivisions = ("альфа", "браво", "чарлі", "дельта", "ехо")
    monkeypatch.setattr(index, "clear_information_unit_directory", lambda *_args: None)
    monkeypatch.setattr(index, "fetch_bchs_files", fetch)
    monkeypatch.setattr(index, "file_subdivision",
                        lambda name: bchs_subdivisions.file_subdivision(name, subdivisions))
    monkeypatch.setattr(index, "missing_subdivisions",
                        lambda names: bchs_subdivisions.missing_subdivisions(names, subdivisions))
    report = run_report.RunReport()

    with run_report.collecting(report):
        index._fetch_bchs_files(DAY)

    assert [item.text for item in report.section(run_report.DONE)] == [
        "Завантажено файлів БЧС: 4, з них за 15.12.2026: 1."]
    asked = report.section(run_report.THEIRS)[0]
    assert asked.text == "Ще не надіслали файлів БЧС (4): БРАВО, ЧАРЛІ, ДЕЛЬТА, ЕХО"
    assert asked.lines == ("Поки взято попередні: за 14.12 - БРАВО, ЧАРЛІ; за 12.12 - ДЕЛЬТА.",)


def _statement_check():
    check = UnitScheduleCheck(DAY)
    check.schedules = [SimpleNamespace(is_read=True)]
    check.outsiders = [{"unit": "Альфа", "file": "Альфа відомість.xlsx", "pib": "ДРУГИЙ Другий Другий", "mark": "роп"}]
    return check


def _purple_lines(capsys):
    """Надруковані рядки; кожен - фіолетовий."""
    lines = capsys.readouterr().out.strip().splitlines()
    assert lines
    assert all(line.startswith(PURPLE) for line in lines)
    return lines


@pytest.mark.parametrize("show", [False, True])
def test_statement_check_shows_people_missing_everywhere_only_with_the_tick(monkeypatch, capsys, tmp_path, show):
    check = _statement_check()
    sheet = str(tmp_path / "mis_match.xlsx")
    sheets = []
    monkeypatch.setattr(index, "check_unit_schedules", lambda *_args, **_kwargs: check)
    monkeypatch.setattr(index, "write_unit_schedules_sheet",
                        lambda _check, _path, show_outsiders: sheets.append(show_outsiders) or sheet)

    assert index._check_unit_schedules(DAY, [], {}, show_outsiders=show) == sheet

    assert sheets == [show]
    lines = _purple_lines(capsys)
    assert "Відомості підрозділів за 15.12.2026: прочитано 1 з 1." in lines[0]
    # Без галочки - лише скільки їх.
    assert len(lines) == (1 if show else 2)
    assert show or "ні в ОБЛІК, ні в БЧС: 1 - не показано" in lines[1]


def test_no_note_without_people_missing_everywhere(monkeypatch, capsys):
    check = _statement_check()
    check.outsiders = []
    check.manual = [{"unit": "Альфа", "file": "Альфа відомість.pdf", "text": "рядок скану"}]
    monkeypatch.setattr(index, "check_unit_schedules", lambda *_args, **_kwargs: check)

    assert index._check_unit_schedules(DAY, [], {}) is None  # розбіжностей немає - аркуша немає

    out = "\n".join(_purple_lines(capsys))
    # Аркуша немає - рядки для ручної перевірки друкуються самі.
    assert "Рядків скану відомостей для ручної перевірки: 1:" in out and "Альфа відомість.pdf: рядок скану" in out
    assert "не показано" not in out


def _report_check():
    check = UnitReportCheck(DAY)
    check.reports = [SimpleNamespace(is_read=True), SimpleNamespace(is_read=False)]
    check.mismatches = [{"unit": "Альфа", "pib": "ПЕРШИЙ Перший Перший", "kind": MISSING_IN_UNIT,
                         "battalion_side": "15.12.2026: У відпустку (ВП)", "unit_brief": ""}]
    check.unread = [{"unit": "Браво", "file": "Браво рапорт.docx",
                     "reason": "на скані не знайдено розділів ПРИБУЛИ/ВИБУЛИ"}]
    check.missing_units = ["Чарлі"]
    return check


def test_report_check_says_what_was_not_read_and_where_the_sheet_is(monkeypatch, capsys):
    """Непрочитаний рапорт (реальний випадок: на скані не знайдено розділів
    ПРИБУЛИ/ВИБУЛИ) - рядком; підрозділ без рапорту - у тексті під таблицею
    аркуша, тож тут про нього нічого."""
    check = _report_check()
    monkeypatch.setattr(index, "check_unit_reports", lambda *_args, **_kwargs: check)
    monkeypatch.setattr(index, "write_unit_reports_sheet", lambda _check, _path: "mis_match.xlsx")

    index._check_unit_reports(DAY, [], [])

    out = "\n".join(_purple_lines(capsys))
    assert "Рапорти підрозділів за 15.12.2026: прочитано 1 з 2." in out
    assert "Рапорт Браво рапорт.docx не перевірено: на скані не знайдено розділів ПРИБУЛИ/ВИБУЛИ." in out
    assert (f"Розбіжностей рапортів підрозділів з рапортом батальйону за 15.12.2026: 1{Style.RESET_ALL} -> mis_match.xlsx"
            in out)
    assert "Чарлі".upper() not in out


def test_report_check_without_mismatches_names_units_without_a_report(monkeypatch, capsys):
    """Розбіжностей немає - немає й аркуша з текстом командирам, тож
    підрозділи без рапорту називаються в терміналі й у підсумку."""
    check = _report_check()
    check.mismatches = []
    monkeypatch.setattr(index, "check_unit_reports", lambda *_args, **_kwargs: check)
    monkeypatch.setattr(index, "write_unit_reports_sheet", lambda _check, _path: None)
    report = run_report.RunReport()

    with run_report.collecting(report):
        assert index._check_unit_reports(DAY, [], []) is None

    assert [item.text for item in report.section(run_report.THEIRS)] == [
        "Ще не надіслали рапортів підрозділів (1): ЧАРЛІ"]


def test_report_check_that_did_not_run_says_why_in_purple(monkeypatch, capsys):
    """Немає рапортів підрозділів чи рапорту батальйону - теж фіолетовим."""
    for error, no_files in (("Немає рапортів підрозділів за 15.12.2026.", True),
                            ("Немає рапорту батальйону за 15.12.2026.", False)):
        check = UnitReportCheck(DAY, error=error, no_files=no_files)
        monkeypatch.setattr(index, "check_unit_reports", lambda *_args, _check=check, **_kwargs: _check)

        assert index._check_unit_reports(DAY, [], []) is None
        [line] = _purple_lines(capsys)
        assert error in line


def test_no_statements_print_nothing(monkeypatch, capsys):
    check = UnitScheduleCheck(DAY, error="Немає відомостей підрозділів за 15.12.2026.", no_files=True)
    monkeypatch.setattr(index, "check_unit_schedules", lambda *_args, **_kwargs: check)

    assert index._check_unit_schedules(DAY, [], {}) is None
    assert capsys.readouterr().out == ""


def test_unit_ocr_cache_drops_only_old_entries(ocr_cache):
    os.makedirs(ocr_cache)
    old, fresh = os.path.join(ocr_cache, "old-0.json"), os.path.join(ocr_cache, "fresh-0.json")
    for path in (old, fresh):
        with open(path, "w", encoding="utf-8") as target:
            target.write("{}")
    long_ago = time.time() - (index.OCR_CACHE_DAYS + 1) * 24 * 60 * 60
    os.utime(old, (long_ago, long_ago))

    assert index._unit_ocr_cache() == ocr_cache
    assert sorted(os.listdir(ocr_cache)) == ["fresh-0.json"]
