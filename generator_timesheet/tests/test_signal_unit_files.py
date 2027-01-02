"""Рапорти й відомості підрозділів з групи Signal: база Signal, розшифрування
й розпізнавання підставлено (вигадані підрозділи й відправники)."""

import os
from datetime import date, datetime

import pypdfium2
import pytest
from PIL import Image

import content.bchs_subdivisions as bchs_subdivisions
import content.signal_unit_files as signal_unit_files
import content.unit_documents as unit_documents
from content.unit_documents import (
    OTHER_KIND,
    REPORT_KIND,
    SCAN_METHOD,
    SCHEDULE_KIND,
    TEXT_METHOD,
    DocumentContent,
)

UNITS = ("Альфа", "Браво", "Чарлі")
DAY = date(2026, 12, 15)
NEXT_DAY = date(2026, 12, 16)
HEADER = "РАПОРТ Дійсним доповідаю, що станом на 16 годину 00 хвилин {} року, відповідно до обліку"


def _ms(day, hour, minute=0):
    return int(datetime(day.year, day.month, day.day, hour, minute).timestamp() * 1000)


def _row(message, path, sent_at, sender, file_name=None, content_type="application/pdf", order=0, edit=None,
         body=None):
    return {"messageId": message, "orderInMessage": order, "editHistoryIndex": edit, "sentAt": sent_at,
            "fileName": file_name, "contentType": content_type, "path": path, "localKey": "", "size": 1,
            "version": 2, "caption": None, "sender": sender, "body": body}


class _Cursor:
    def __init__(self, rows):
        self.rows = rows

    def execute(self, _sql, _params=()):
        pass

    def fetchall(self):
        keys = ("messageId", "orderInMessage", "editHistoryIndex", "sentAt", "fileName", "contentType", "path",
                "localKey", "size", "version", "caption", "sender", "body")
        return [tuple(row[key] for key in keys) for row in self.rows]


class _Db:
    def close(self):
        pass


@pytest.fixture
def decrypted():
    """{розшифрований файл: path вкладення}."""
    return {}


@pytest.fixture
def signal(monkeypatch, decrypted):
    """Підставлений Signal: rows - вкладення групи, kinds - {path: вид за
    вмістом}, classified - шляхи документів, вид яких визначено за вмістом.
    Повертає (rows, kinds, classified). Текст документів порожній - задає
    його фікстура headers."""
    rows, kinds, classified = [], {}, []
    fake_units = lambda name, subdivisions=UNITS: bchs_subdivisions.file_subdivision(name, UNITS)  # noqa: E731
    monkeypatch.setattr(signal_unit_files, "file_subdivision", fake_units)
    monkeypatch.setattr(unit_documents, "file_subdivision", fake_units)
    monkeypatch.setattr(signal_unit_files, "BCHS_EXPECTED_SUBDIVISIONS", UNITS)
    monkeypatch.setattr(signal_unit_files, "_signal_source_dir", lambda: "signal")
    monkeypatch.setattr(signal_unit_files, "_open_db", lambda _source: (_Db(), _Cursor(rows)))
    monkeypatch.setattr(signal_unit_files, "_find_conversation_id", lambda _cursor, _name: 1)

    def decrypt(_source, row, target):
        decrypted[target] = row["path"]
        if (row["contentType"] or "").startswith("image/"):
            Image.new("RGB", (400, 560), "white").save(target, "JPEG")
        else:
            with open(target, "wb") as out:
                out.write(row["path"].encode())
        return True

    def classify(path, cache_dir=None):
        classified.append(decrypted[path])
        return kinds[decrypted[path]], DocumentContent(SCAN_METHOD)

    monkeypatch.setattr(signal_unit_files, "_decrypt_to", decrypt)
    monkeypatch.setattr(signal_unit_files, "classify_document", classify)
    monkeypatch.setattr(signal_unit_files, "read_document", lambda _path, cache_dir=None: DocumentContent(SCAN_METHOD))
    return rows, kinds, classified


@pytest.fixture
def headers(signal, decrypted, monkeypatch):
    """Повертає (dates, read): dates - {path: дата в шапці рапорту ("15
    грудня 2026")}, read - які документи читали заради шапки."""
    dates, read = {}, []

    def read_document(path, cache_dir=None):
        read.append(decrypted[path])
        return DocumentContent(TEXT_METHOD, [("text", HEADER.format(dates.get(decrypted[path], "")))])

    monkeypatch.setattr(signal_unit_files, "read_document", read_document)
    return dates, read


@pytest.fixture
def fetch(tmp_path):
    """fetch(день) -> (UnitFilesResult, {вид: назви файлів у теці дня})."""
    def run(day):
        roots = {REPORT_KIND: tmp_path / "report_unit", SCHEDULE_KIND: tmp_path / "schedule_unit"}
        result = signal_unit_files.fetch_unit_documents(
            day, str(roots[REPORT_KIND]), str(roots[SCHEDULE_KIND]), "група")
        folders = {kind: root / day.strftime("%d.%m.%Y") for kind, root in roots.items()}
        return result, {kind: sorted(os.listdir(folder)) for kind, folder in folders.items() if folder.is_dir()}
    return run


def test_documents_of_the_day_go_to_their_folders(signal, tmp_path):
    rows, kinds, classified = signal
    rows.extend([
        # Відправник "b" надсилав файли Браво - тож "15.12.26.pdf" від нього теж Браво.
        _row("m0", "p0", _ms(date(2026, 12, 10), 9), "b", "БЧС Браво 10.12.2026.xlsx",
             "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"),
        _row("m1", "p1", _ms(DAY, 7), "a", "Рапорт Альфа.pdf"),
        _row("m2", "p2", _ms(DAY, 8), "a", "Рапорт Альфа 15.12.2026.pdf"),
        _row("m2", "p2", _ms(DAY, 8), "a", "Рапорт Альфа 15.12.2026.pdf", edit=0),  # відредаговане
        _row("m3", "p3", _ms(DAY, 9), "b", "15.12.26.pdf"),
        _row("m4", "p4a", _ms(DAY, 10, 30), "c", content_type="image/jpeg", order=0),
        _row("m4", "p4b", _ms(DAY, 10, 30), "c", content_type="image/jpeg", order=1),
        _row("m5", "p5", _ms(DAY, 11), "c", content_type="image/jpeg"),
        _row("m6", "p6", _ms(DAY, 12), "a", "БЧС Альфа 15.12.2026.xlsx",
             "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"),
        _row("m7", "p7", _ms(DAY, 13), "a", "голосове.aac", "audio/aac"),
        _row("m8", "p8", _ms(date(2026, 12, 14), 9), "b", "Рапорт Браво.pdf"),
    ])
    kinds.update({"p3": SCHEDULE_KIND, "p4a": REPORT_KIND, "p5": OTHER_KIND})
    report_root, schedule_root = tmp_path / "report_unit", tmp_path / "schedule_unit"
    # Відомість Альфи є в теці попередньої дати, але відомостей не чекаємо:
    # немає відомості - ніхто не на РОП/ВОП.
    (schedule_root / "10.12.2026").mkdir(parents=True)
    (schedule_root / "10.12.2026" / "Альфа відомість.xlsx").write_bytes(b"")
    (report_root / "15.12.2026").mkdir(parents=True)
    (report_root / "15.12.2026" / "старий.pdf").write_bytes(b"")
    (report_root / "14.12.2026").mkdir()
    (report_root / "14.12.2026" / "вчорашній.pdf").write_bytes(b"")
    calls = []

    result = signal_unit_files.fetch_unit_documents(DAY, str(report_root), str(schedule_root), "група",
                                                    progress=lambda *state: calls.append(state))

    photo = f"фото {datetime.fromtimestamp(_ms(DAY, 10, 30) / 1000):%H-%M}.pdf"
    assert sorted(os.listdir(report_root / "15.12.2026")) == sorted(["Рапорт Альфа 15.12.2026.pdf", photo])
    assert os.listdir(report_root / "14.12.2026") == ["вчорашній.pdf"]
    assert os.listdir(schedule_root / "15.12.2026") == ["Браво - 15.12.26.pdf"]
    assert result.saved == {
        REPORT_KIND: [("Альфа", "Рапорт Альфа 15.12.2026.pdf"), (None, photo)],
        SCHEDULE_KIND: [("Браво", "Браво - 15.12.26.pdf")],
    }
    assert result.late == {}
    assert result.skipped == 1 and result.unclassified == [] and result.failed == []
    # Рапорт подають усі підрозділи: у Браво є лише вчорашній, Чарлі не
    # надсилав нічого - обидва без рапорту за 15.12.
    assert result.missing == ["Браво", "Чарлі"]
    pdf = pypdfium2.PdfDocument(str(report_root / "15.12.2026" / photo))
    try:
        assert len(pdf) == 2  # два фото одного повідомлення - сторінки одного документа
    finally:
        pdf.close()
    assert sorted(classified) == ["p3", "p4a", "p5"]  # вид за вмістом: "15.12.26.pdf" і два повідомлення з фото
    # Хід - після кожного документа дня: 0/5 ... 5/5, наприкінці чекати нічого.
    assert [call[:2] for call in calls] == [(step, 5) for step in range(6)]
    assert calls[0][2] is None and calls[-1][2] == 0.0


def test_report_sent_a_day_later_belongs_to_the_date_in_its_name(signal, fetch):
    """Реальний випадок: рапорт "... 24.12.26.pdf" підрозділ надіслав 25.12 -
    а програма писала "Немає рапорту підрозділу за 24.12". Тепер він - за
    дату з назви, і рапортом за день надсилання не вважається. Відомість -
    так само."""
    rows, _kinds, _classified = signal
    rows.extend([
        _row("m1", "p1", _ms(DAY, 9), "b", "Рапорт Браво 15.12.26.pdf"),
        _row("m2", "p2", _ms(NEXT_DAY, 12, 2), "a", "Рапорт Альфа 15.12.26.pdf"),
        _row("m3", "p3", _ms(NEXT_DAY, 12, 5), "a", "Відомість РОП Альфа 15_12_2026.pdf"),
        _row("m4", "p4", _ms(NEXT_DAY, 13), "b", "Рапорт Браво 16.12.26.pdf"),
        _row("m5", "p5", _ms(NEXT_DAY, 14), "b", "Рапорт Браво 15.12.26 виправлений.pdf"),
    ])

    result, files = fetch(DAY)

    assert files == {REPORT_KIND: ["Рапорт Альфа 15.12.26.pdf", "Рапорт Браво 15.12.26 виправлений.pdf"],
                     SCHEDULE_KIND: ["Відомість РОП Альфа 15_12_2026.pdf"]}
    assert result.missing == ["Чарлі"]
    assert result.late == {REPORT_KIND: [("Альфа", "Рапорт Альфа 15.12.26.pdf", NEXT_DAY),
                                         ("Браво", "Рапорт Браво 15.12.26 виправлений.pdf", NEXT_DAY)],
                           SCHEDULE_KIND: [("Альфа", "Відомість РОП Альфа 15_12_2026.pdf", NEXT_DAY)]}

    result, files = fetch(NEXT_DAY)

    assert files == {REPORT_KIND: ["Рапорт Браво 16.12.26.pdf"]}
    assert result.missing == ["Альфа", "Чарлі"] and result.late == {}


def test_late_report_without_a_date_in_its_name_is_found_by_its_header(signal, headers, fetch):
    """Підрозділи надсилають і "Щоденний рапорт.pdf" без дати: рапорт за
    обрану дату шукаємо й серед пізніших таких - за датою в шапці, але лише
    від підрозділів без рапорту."""
    rows, kinds, _classified = signal
    dates, read = headers
    rows.extend([
        _row("m1", "p1", _ms(DAY, 9), "b", "Рапорт Браво.pdf"),
        _row("m2", "p2", _ms(NEXT_DAY, 9), "a", "Рапорт Альфа.pdf"),
        _row("m3", "p3", _ms(NEXT_DAY, 10), "b", "Рапорт Браво.pdf"),
        _row("m4", "p4", _ms(NEXT_DAY, 11), "a", content_type="image/jpeg", body="Альфа"),
    ])
    kinds["p4"] = OTHER_KIND  # фото відпускного квитка наступного дня - у підсумках не рахується
    dates.update({"p1": "15 грудня 2026", "p2": "15 грулня 2026", "p3": "16 грудня 2026"})

    result, files = fetch(DAY)

    assert files == {REPORT_KIND: ["Рапорт Альфа.pdf", "Рапорт Браво.pdf"]}
    assert result.late == {REPORT_KIND: [("Альфа", "Рапорт Альфа.pdf", NEXT_DAY)]}
    assert result.missing == ["Чарлі"] and result.skipped == 0
    assert read == ["p1", "p2"]  # пізніший рапорт Браво не читали: рапорт за обрану дату вже є

    result, files = fetch(NEXT_DAY)

    assert files == {REPORT_KIND: ["Рапорт Браво.pdf"]} and result.missing == ["Альфа", "Чарлі"]


def test_report_whose_header_or_name_was_not_updated_stays_with_its_day(signal, headers, fetch):
    """Учорашня дата лишилася в шапці (а рапорт за вчора підрозділ уже
    надіслав) чи в назві (а в шапці - день надсилання): це рапорт за день
    надсилання, а не запізнілий."""
    rows, _kinds, _classified = signal
    dates, _read = headers
    rows.extend([
        _row("m1", "p1", _ms(DAY, 9), "a", "Рапорт Альфа.pdf"),
        _row("m2", "p2", _ms(NEXT_DAY, 9), "a", "Рапорт Альфа.pdf"),
        _row("m3", "p3", _ms(DAY, 9), "b", "Рапорт Браво 15.12.pdf"),
        _row("m4", "p4", _ms(NEXT_DAY, 9), "b", "Рапорт Браво 15.12.pdf"),
    ])
    dates.update({"p1": "15 грудня 2026", "p2": "15 грудня 2026", "p4": "16 грудня 2026"})

    for day in (DAY, NEXT_DAY):
        result, files = fetch(day)
        assert len(files[REPORT_KIND]) == 2 and result.late == {} and result.missing == ["Чарлі"]


@pytest.mark.parametrize("name, expected", [
    ("Рапорт Альфа 15.12.26.pdf", DAY), ("Рапорт_15_12_2026.pdf", DAY), ("Рапорт 1РМП 15.12.pdf", DAY),
    ("Рапорт АЛ.Б.14.12.26_20261215_0001.pdf", date(2026, 12, 14)),
    ("Рапорт 15.12.2027.pdf", DAY),        # помилка в році (реальний випадок)
    ("Рапорт 12.12.2026.pdf", date(2026, 12, 12)),
    ("Рапорт 11.12.2026.pdf", None),       # давніше, ніж шукаємо
    ("Рапорт 16.12.2026.pdf", None),       # ще не настало
    ("Відомість РОП-ВОП 12.2026.pdf", None), ("Рапорт Альфа.pdf", None),
])
def test_day_in_the_file_name(name, expected):
    row = _row("m1", "p1", _ms(DAY, 9), "a", name)

    assert signal_unit_files._Document([row], row["sentAt"], name, ".pdf").named_day == expected


def test_persistent_cache_is_used_for_recognition(signal, tmp_path, monkeypatch):
    """Постійний кеш (constants.OCR_CACHE_DIR): фото розпізнається з кешем
    у ньому, а не в тимчасовій теці, і в теку дати нічого не переноситься."""
    rows, _kinds, _classified = signal
    rows.extend([
        _row("m0", "p0", _ms(DAY, 8), "a", "БЧС Альфа 15.12.2026.xlsx",
             "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"),
        _row("m1", "p1", _ms(DAY, 9), "a", content_type="image/jpeg"),
    ])
    caches = []

    def classify(path, cache_dir=None):
        caches.append(cache_dir)
        return REPORT_KIND, DocumentContent(SCAN_METHOD)

    monkeypatch.setattr(signal_unit_files, "classify_document", classify)
    cache = str(tmp_path / ".ocr")
    report_root = tmp_path / "report_unit"

    result = signal_unit_files.fetch_unit_documents(DAY, str(report_root), str(tmp_path / "schedule_unit"), "група",
                                                    cache_dir=cache)

    assert caches == [cache]
    assert result.saved[REPORT_KIND] == [("Альфа", f"Альфа - фото {datetime.fromtimestamp(_ms(DAY, 9) / 1000):%H-%M}.jpg")]
    assert ".ocr" not in os.listdir(report_root / "15.12.2026")


def test_personal_report_does_not_replace_the_daily_one(signal, decrypted, fetch, monkeypatch):
    """Реальні випадки 19, 23 і 24.12.2026: у групу надсилають і особисті
    рапорти на відпустку (фото з підписом "рапорт на ..."). Від підрозділу
    береться один рапорт - найсвіжіший, тож особистий не має стати на місце
    щоденного без дати в назві."""
    rows, kinds, classified = signal
    texts = {"p2": "РАПОРТ Прошу Вас надати мені щорічну відпустку"}
    monkeypatch.setattr(signal_unit_files, "read_document", lambda path, cache_dir=None: DocumentContent(
        TEXT_METHOD, [("text", texts.get(decrypted[path], HEADER.format("15 грудня 2026")))]))
    rows.extend([
        _row("m1", "p1", _ms(DAY, 9), "a", "Щоденний рапорт Альфа.pdf"),
        _row("m2", "p2", _ms(DAY, 12), "a", "Рапорт Альфа.pdf"),
        _row("m3", "p3", _ms(DAY, 13), "a", content_type="image/jpeg", body="Альфа: довідка, рапорт на відпустку"),
        _row("m4", "p4", _ms(DAY, 14), "b", content_type="image/jpeg", body="Щоденний рапорт Браво"),
        _row("m5", "p5", _ms(DAY, 15), "c", "Рапорт Чарлі.pdf"),
    ])
    kinds["p3"] = OTHER_KIND

    result, files = fetch(DAY)

    photo = f"фото {datetime.fromtimestamp(_ms(DAY, 14) / 1000):%H-%M}.jpg"
    assert files == {REPORT_KIND: sorted(["Щоденний рапорт Альфа.pdf", f"Браво - {photo}", "Рапорт Чарлі.pdf"])}
    assert result.skipped == 2 and result.missing == [] and result.unclassified == []
    assert classified == ["p3"]  # "щоденний" у підписі фото - вид уже відомий


def test_unreadable_document_is_reported_and_not_saved(signal, tmp_path, monkeypatch):
    rows, _kinds, _classified = signal
    rows.append(_row("m1", "p1", _ms(DAY, 9), "a", "скан.doc", "application/msword"))

    result = signal_unit_files.fetch_unit_documents(DAY, str(tmp_path / "r"), str(tmp_path / "s"), "група")

    assert result.unclassified == [("скан.doc", "формат .doc не прочитати")]
    assert result.saved == {} and not os.path.exists(tmp_path / "r")


def test_sender_unit_needs_a_clear_majority():
    rows = ([{"fileName": "БЧС Альфа.xlsx", "sender": "a"}] * 4 + [{"fileName": "БЧС Браво.xlsx", "sender": "a"}]
            + [{"fileName": "БЧС Альфа.xlsx", "sender": "b"}] * 3 + [{"fileName": "Браво.pdf", "sender": "b"}] * 2)
    original = signal_unit_files.file_subdivision
    signal_unit_files.file_subdivision = lambda name: bchs_subdivisions.file_subdivision(name, UNITS)
    try:
        assert signal_unit_files.sender_units(rows) == {"a": "Альфа"}
    finally:
        signal_unit_files.file_subdivision = original
