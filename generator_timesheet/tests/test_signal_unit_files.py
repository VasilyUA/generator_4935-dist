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
from content.unit_documents import OTHER_KIND, REPORT_KIND, SCAN_METHOD, SCHEDULE_KIND, DocumentContent

UNITS = ("Альфа", "Браво", "Чарлі")
DAY = date(2026, 12, 15)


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
def signal(monkeypatch):
    """Підставлений Signal: rows - вкладення групи, kinds - {path: вид за
    вмістом}, classified - шляхи документів, вид яких визначено за вмістом.
    Повертає (rows, kinds, classified)."""
    rows, kinds, decrypted, classified = [], {}, {}, []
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
    return rows, kinds, classified


def test_documents_of_the_day_go_to_their_folders(signal, tmp_path):
    rows, kinds, classified = signal
    rows.extend([
        # Відправник "b" надсилав файли Браво - тож "13.12.26.pdf" від нього теж Браво.
        _row("m0", "p0", _ms(date(2026, 12, 10), 9), "b", "БЧС Браво 10.12.2026.xlsx",
             "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"),
        _row("m1", "p1", _ms(DAY, 7), "a", "Рапорт Альфа.pdf"),
        _row("m2", "p2", _ms(DAY, 8), "a", "Рапорт Альфа 15.12.2026.pdf"),
        _row("m2", "p2", _ms(DAY, 8), "a", "Рапорт Альфа 15.12.2026.pdf", edit=0),  # відредаговане
        _row("m3", "p3", _ms(DAY, 9), "b", "13.12.26.pdf"),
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
    assert os.listdir(schedule_root / "15.12.2026") == ["Браво - 13.12.26.pdf"]
    assert result.saved == {
        REPORT_KIND: [("Альфа", "Рапорт Альфа 15.12.2026.pdf"), (None, photo)],
        SCHEDULE_KIND: [("Браво", "Браво - 13.12.26.pdf")],
    }
    assert result.skipped == 1 and result.unclassified == [] and result.failed == []
    # Рапорт подають усі підрозділи: у Браво є лише вчорашній, Чарлі не
    # надсилав нічого - обидва без рапорту за 15.12.
    assert result.missing == ["Браво", "Чарлі"]
    pdf = pypdfium2.PdfDocument(str(report_root / "15.12.2026" / photo))
    try:
        assert len(pdf) == 2  # два фото одного повідомлення - сторінки одного документа
    finally:
        pdf.close()
    assert sorted(classified) == ["p3", "p4a", "p5"]  # вид за вмістом: "13.12.26.pdf" і два повідомлення з фото
    # Хід - після кожного документа дня: 0/5 ... 5/5, наприкінці чекати нічого.
    assert [call[:2] for call in calls] == [(step, 5) for step in range(6)]
    assert calls[0][2] is None and calls[-1][2] == 0.0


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
