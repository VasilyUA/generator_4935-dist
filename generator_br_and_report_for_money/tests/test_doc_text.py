import struct
import sys
import zipfile
from pathlib import Path

sys.path.append(str(Path(__file__).resolve().parent.parent))

import pytest
from docx import Document

import content.document_content_search as dcs
from content.doc_text import DocTextError, doc_text

_FREE, _END = 0xFFFFFFFF, 0xFFFFFFFE


def _ole_file(streams):
    """Найпростіший файл-контейнер Office 97 з потоками streams ({назва: байти})."""
    sectors, chains, places = [], [], []
    for data in streams.values():
        data = data.ljust(4096, b"\0")  # менші потоки лежать інакше
        data = data.ljust(-(-len(data) // 512) * 512, b"\0")
        first, count = 2 + len(sectors), len(data) // 512
        places.append((first, len(data)))
        chains += [first + index + 1 for index in range(count - 1)] + [_END]
        sectors += [data[start:start + 512] for start in range(0, len(data), 512)]
    table = [0xFFFFFFFD, _END, *chains]
    assert len(table) <= 128

    def entry(name, kind, child, right, start, size):
        raw = (name + "\0").encode("utf-16-le")
        return struct.pack("<64sHBBIII16sIQQIII", raw, len(raw), kind, 1, _FREE, right, child, b"", 0, 0, 0, start, size, 0)

    names = list(streams)
    directory = [entry("Root Entry", 5, 1, _FREE, _END, 0)]
    for index, name in enumerate(names):
        directory.append(entry(name, 2, _FREE, index + 2 if index + 1 < len(names) else _FREE, *places[index]))
    header = struct.pack("<8s16sHHHHH6sIIIIIIIII", b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1", b"", 0x3E, 3, 0xFFFE, 9, 6, b"",
                         0, 1, 1, 0, 4096, _END, 0, _END, 0) + struct.pack("<109I", 0, *[_FREE] * 108)
    return (header + struct.pack("<128I", *table, *[_FREE] * (128 - len(table)))
            + b"".join(directory).ljust(512, b"\0") + b"".join(sectors))


def _old_doc(pieces, tail="", flags=0x0200, version=0x00C1, lost=0):
    """Старий .doc: pieces - [(текст, чи по байту на літеру)]; tail - текст
    колонтитулів, що йде за основною частиною; lost - скільки літер основної
    частини перелік шматків не згадує."""
    main = bytearray(0x400)
    bounds, records, length = [0], [], sum(len(text) for text, _short in pieces)
    for text, short in [*pieces, (tail, False)]:
        place = len(main)
        main += text.encode("cp1252" if short else "utf-16-le")
        bounds.append(bounds[-1] + len(text))
        records.append(struct.pack("<HIH", 0, place * 2 | 0x40000000 if short else place, 0))
    plan = struct.pack(f"<{len(bounds)}i", *bounds) + b"".join(records)
    clx = b"\x01" + struct.pack("<H", 3) + b"abc" + b"\x02" + struct.pack("<I", len(plan)) + plan
    struct.pack_into("<HH", main, 0, 0xA5EC, version)
    struct.pack_into("<H", main, 0x0A, flags)
    struct.pack_into("<i", main, 0x4C, length + lost)
    struct.pack_into("<II", main, 0x01A2, 16, len(clx))
    return _ole_file({"WordDocument": bytes(main), "1Table" if flags & 0x0200 else "0Table": b"\0" * 16 + clx})


@pytest.mark.parametrize("flags", [0x0200, 0])
def test_doc_text_joins_pieces_of_both_kinds_and_skips_headers(flags):
    data = _old_doc([("№ 1234 ", False), ("abc 07.12.2026\r", True), ("Продовжити оборону\r", False)], tail="КОЛОНТИТУЛ", flags=flags)
    assert doc_text(data) == "№ 1234 abc 07.12.2026\rПродовжити оборону\r"


def test_doc_text_looks_like_the_text_word_gives():
    """Клітинки таблиць - "\\r\\x07" (інакше сусідні слова злипаються), якір
    малюнка зникає, з поля лишається результат, а не код."""
    data = _old_doc([("ПЕРШИЙ\x07ДРУГИЙ\x07\x08від \x13 DATE \\@ \x13 X \x15\x1407.12.2026\x15 року", False)])
    assert doc_text(data) == "ПЕРШИЙ\r\x07ДРУГИЙ\r\x07від 07.12.2026 року"


@pytest.mark.parametrize("data", [
    b"", b"{\\rtf1 text}", _old_doc([("таємно", False)], flags=0x0300), _old_doc([("давній", False)], version=0x0065),
    _old_doc([("обірваний", False)])[:1500], _old_doc([("неповний", False)], lost=20),
], ids=["empty", "rtf", "password", "word95", "cut", "incomplete"])
def test_doc_text_refuses_what_only_word_can_read(data):
    with pytest.raises(DocTextError):
        doc_text(data)


def _word_must_not_start(monkeypatch):
    def fail(*_args, **_kwargs):
        raise AssertionError("Word тут не потрібен")
    monkeypatch.setattr(dcs, "extract_document_text_via_word_com", fail)


def test_old_doc_is_read_without_word(tmp_path, monkeypatch):
    """Регресія: сотні .doc з архівів БРГ відкривались у Word по одному - хвилина на кожен запуск."""
    _word_must_not_start(monkeypatch)
    path = tmp_path / "file.doc"
    path.write_bytes(_old_doc([("Продовжити оборону", False)]))
    assert dcs.extract_document_text(str(path)) == "Продовжити оборону"


def test_docx_named_doc_is_read_without_word(tmp_path, monkeypatch):
    _word_must_not_start(monkeypatch)
    path = tmp_path / "file.doc"
    document = Document()
    document.add_paragraph("Текст .docx під назвою .doc")
    document.save(path)
    assert "Текст .docx під назвою .doc" in dcs.extract_document_text(str(path))


def test_doc_only_word_can_read_goes_to_word(tmp_path, monkeypatch):
    monkeypatch.setattr(dcs, "extract_document_text_via_word_com", lambda path, errors, name: "через Word")
    path = tmp_path / "file.doc"
    for data in (_old_doc([("таємно", False)], flags=0x0300), b"{\\rtf1 text}"):
        path.write_bytes(data)
        assert dcs.extract_document_text(str(path)) == "через Word"
    with zipfile.ZipFile(path, "w") as archive:
        archive.writestr("не Word.txt", "x")
    assert dcs.extract_document_text(str(path)) == "через Word"
