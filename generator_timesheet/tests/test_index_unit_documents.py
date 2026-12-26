"""Що друкує index про рапорти й відомості підрозділів (вигадані підрозділи).

Рішення користувача 15.12.2026: без рядків про хід ("Читаю рапорт/відомість
...", "Signal: визначаю вид документа ..."); рапорт подають усі підрозділи -
скільки з усіх його надали, а кожен без рапорту червоним; немає відомості -
отже, ніхто з підрозділу не на РОП/ВОП/ТОТ/ТМП, тож про відсутні відомості
нічого не друкується; розбіжності відомостей і люди, яких немає ні в ОБЛІК,
ні в БЧС, - лише на аркуші "Відомості підрозділів".

18.12.2026: аркуші - лише з розбіжностями; розбіжності, непрочитані файли й
підрозділи без рапорту - ще й у Повідомлення_командирам.txt; людей, яких
немає ні в ОБЛІК, ні в БЧС, показувати чи ні - питання в терміналі.

25.12.2026: усе, що друкують ці дві звірки, - фіолетовим (не червоним,
зеленим, сірим, синім чи жовтим), щоб їх було видно серед решти рядків;
лише рядок "Повідомлення командирам підрозділів - ..." - зеленим, як і в
інших звірок (виправлення користувача того ж дня)."""

import os
import time
from datetime import date
from types import SimpleNamespace

import pytest
from colorama import Fore

import index
from utils.logging_utils import PURPLE
from content.signal_unit_files import UnitFilesResult
import content.commander_message as commander_message
from content.unit_documents import REPORT_KIND, SCHEDULE_KIND
from content.unit_report_checker import MISSING_IN_UNIT, UnitReportCheck
from content.unit_schedule_checker import OUTSIDER_ISSUE, UnitScheduleCheck

DAY = date(2026, 12, 15)


@pytest.fixture(autouse=True)
def message_file(monkeypatch, tmp_path):
    """Повідомлення командирам - у тимчасовій теці, без записів інших тестів."""
    path = str(tmp_path / "Повідомлення_командирам.txt")
    monkeypatch.setattr(index, "COMMANDERS_MESSAGE_FILE_NAME", path)
    monkeypatch.setattr(commander_message, "_entries_by_path", {})
    return path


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
    assert len(lines) == 4
    assert ("Завантажено рапортів підрозділів за 15.12.2026: 1 з 3. Ще 1 - підрозділ не визначено: "
            "фото 10-30.pdf. Надіслано пізніше: АЛЬФА - 16.12, фото 10-30.pdf - 17.12.") in lines[0]
    assert "Немає рапорту підрозділу БРАВО за 15.12.2026." in lines[1]
    assert "Немає рапорту підрозділу ЧАРЛІ за 15.12.2026." in lines[2]
    assert "Завантажено відомостей підрозділів за 15.12.2026: 1." in lines[3] and "пізніше" not in lines[3]


def _statement_check():
    check = UnitScheduleCheck(DAY)
    check.schedules = [SimpleNamespace(is_read=True)]
    check.outsiders = [{"unit": "Альфа", "file": "Альфа відомість.xlsx", "pib": "ДРУГИЙ Другий Другий", "mark": "роп"}]
    return check


def _purple_lines(capsys):
    """Надруковані рядки; кожен - фіолетовий, а про файл повідомлення
    командирам - зелений."""
    lines = capsys.readouterr().out.strip().splitlines()
    assert lines
    for line in lines:
        assert line.startswith(Fore.GREEN if "Повідомлення командирам підрозділів - " in line else PURPLE)
    return lines


@pytest.mark.parametrize("show", [False, True])
def test_statement_check_asks_whether_to_show_people_missing_everywhere(monkeypatch, capsys, tmp_path,
                                                                       message_file, show):
    check = _statement_check()
    sheet = str(tmp_path / "mis_match.xlsx")
    questions, sheets = [], []
    monkeypatch.setattr(index, "check_unit_schedules", lambda *_args, **_kwargs: check)
    monkeypatch.setattr(index, "ask_yes_no", lambda text, default: questions.append((text, default)) or show)
    monkeypatch.setattr(index, "write_unit_schedules_sheet",
                        lambda _check, _path, show_outsiders: sheets.append(show_outsiders) or sheet)
    monkeypatch.setattr(index, "unit_schedule_message_entries",
                        lambda _check, with_outsiders: [("Альфа", "ПЕРШИЙ Перший Перший", ["розбіжність"])]
                        + ([("Альфа", "ДРУГИЙ Другий Другий", [OUTSIDER_ISSUE])] if with_outsiders else []))

    assert index._check_unit_schedules(DAY, [], {}) == sheet

    assert questions == [("Показати людей з відомостей, яких немає ні в ОБЛІК, ні в БЧС (1)?", False)]
    assert sheets == [show]
    lines = _purple_lines(capsys)
    assert len(lines) == 2 and "Відомості підрозділів за 15.12.2026: прочитано 1 з 1." in lines[0]
    assert f"Повідомлення командирам підрозділів - {message_file}" in lines[1]
    text = open(message_file, encoding="utf-8").read()
    assert text.startswith("Командири підрозділів нижчевказаних перевірте відомості РОП/ВОП за 15.12.2026 (звірено з "
                           "ТАБЕЛЕМ файлів БЧС):\nАльфа ПЕРШИЙ Перший Перший - розбіжність\n")
    assert ("ДРУГИЙ Другий Другий - " + OUTSIDER_ISSUE in text) == show


def test_no_question_without_people_missing_everywhere(monkeypatch, capsys, message_file):
    check = _statement_check()
    check.outsiders = []
    check.manual = [{"unit": "Альфа", "file": "Альфа відомість.pdf", "text": "рядок скану"}]
    monkeypatch.setattr(index, "check_unit_schedules", lambda *_args, **_kwargs: check)
    monkeypatch.setattr(index, "ask_yes_no", lambda *_args, **_kwargs: pytest.fail("питання не потрібне"))

    assert index._check_unit_schedules(DAY, [], {}) is None  # розбіжностей немає - аркуша немає

    out = "\n".join(_purple_lines(capsys))
    # Аркуша немає - рядки для ручної перевірки друкуються самі.
    assert "Рядків скану відомостей для ручної перевірки: 1:" in out and "Альфа відомість.pdf: рядок скану" in out
    assert "Повідомлення командирам" not in out


def test_report_check_writes_its_section_below_the_bchs_one(monkeypatch, capsys, message_file):
    """Розділ рапортів - нижче повідомлення за звіркою з БЧС, хоч би в якому
    порядку їх записано; підрозділ без рапорту і непрочитаний рапорт - теж
    там (реальний випадок: на скані не знайдено розділів ПРИБУЛИ/ВИБУЛИ)."""
    check = UnitReportCheck(DAY)
    check.reports = [SimpleNamespace(is_read=True), SimpleNamespace(is_read=False)]
    check.mismatches = [{"unit": "Альфа", "pib": "ПЕРШИЙ Перший Перший", "kind": MISSING_IN_UNIT,
                         "battalion_side": "15.12.2026: У відпустку (ВП)", "unit_brief": ""}]
    check.unread = [{"unit": "Браво", "file": "Браво рапорт.docx",
                     "reason": "на скані не знайдено розділів ПРИБУЛИ/ВИБУЛИ"}]
    check.missing_units = ["Чарлі"]
    monkeypatch.setattr(index, "check_unit_reports", lambda *_args, **_kwargs: check)
    monkeypatch.setattr(index, "write_unit_reports_sheet", lambda _check, _path: "mis_match.xlsx")

    index._check_unit_reports(DAY, [], [])
    commander_message.update_message_file(message_file, commander_message.PAYMENTS_SOURCE,
                                          [("Альфа", "ДРУГИЙ Другий Другий", ["Звання: сержант"])])

    assert open(message_file, encoding="utf-8").read() == (
        "Командири підрозділів нижчевказаних виправте табель в своїх файлах БЧС для військовослужбовців:\n"
        "Альфа ДРУГИЙ Другий Другий - Звання: сержант\n"
        "\n"
        "Командири підрозділів нижчевказаних перевірте щоденні рапорти за 15.12.2026 (звірено з рапортом "
        "батальйону):\n"
        "Альфа ПЕРШИЙ Перший Перший - немає в рапорті підрозділу, а в рапорті батальйону 15.12.2026: "
        "У відпустку (ВП)\n"
        "\n"
        "Браво рапорт «Браво рапорт.docx» - не перевірено: на скані не знайдено розділів ПРИБУЛИ/ВИБУЛИ\n"
        "\n"
        "Чарлі рапорт за 15.12.2026 - не надійшов\n"
    )
    out = "\n".join(_purple_lines(capsys))
    assert "Рапорти підрозділів за 15.12.2026: прочитано 1 з 2." in out
    assert "Рапорт Браво рапорт.docx не перевірено: на скані не знайдено розділів ПРИБУЛИ/ВИБУЛИ." in out
    assert "Розбіжностей рапортів підрозділів з рапортом батальйону за 15.12.2026: 1 - див. mis_match.xlsx" in out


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
