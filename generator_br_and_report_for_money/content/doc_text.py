"""Текст старого документа Word (.doc) напряму з файлу, без самого Word.

Word відкриває кожен .doc окремо (близько 0,15 с на файл), а в архівах БРГ за
місяць їх сотні - зчитування теки тривало хвилину. Тут файл читається напряму: він
складається з потоків (розбирає xlrd.compdoc - той самий контейнер, що й у .xls),
а текст лежить шматками, перелік яких - у таблиці потоку "0Table"/"1Table"
([MS-DOC]: FibRgFcLcb97.fcClx, PlcPcd). На 641 файлі .doc з архівів БРГ за два місяці
текст той самий, що й Range.Text у Word, крім регістру слів із форматуванням
"усі великі" (Word віддає їх великими літерами, у файлі - як набрано).

Захищений паролем, пошкоджений чи незвичний файл - DocTextError: його
читає Word (content/document_content_search.py)."""
import io
import re
import struct

from xlrd.compdoc import SIGNATURE, CompDoc

_WORD_MARK = 0xA5EC
_WORD_97 = 0x00C1  # старіші версії мають іншу будову
_FLAG_SECOND_TABLE = 0x0200
_FLAGS_PROTECTED = 0x0100 | 0x8000  # зашифровано | закрито паролем простим способом
_COMPRESSED = 0x40000000  # шматок - по байту на літеру (cp1252), інакше UTF-16
_FIELD_PARTS_RE = re.compile("([\x13\x14\x15])")


class DocTextError(Exception):
    pass


def is_old_doc(data):
    """Чи це справді старий .doc: під цією назвою буває і .docx."""
    return data[:len(SIGNATURE)] == SIGNATURE


def doc_text(data):
    """Текст основної частини документа (без колонтитулів і виносок); абзаци
    розділено "\\r", клітинки таблиць - "\\r\\x07", як у Word."""
    if not is_old_doc(data):
        raise DocTextError("не старий .doc")
    try:
        text = _main_text(data)
    except DocTextError:
        raise
    except Exception as error:  # обірваний чи пошкоджений файл
        raise DocTextError(repr(error)) from error
    return _without_field_codes(text).replace("\x07", "\r\x07").replace("\x08", "")


def _main_text(data):
    container = CompDoc(data, logfile=io.StringIO())
    main = container.get_named_stream("WordDocument")
    if not main:
        raise DocTextError("немає тексту Word")
    mark, version = struct.unpack_from("<HH", main, 0)
    flags, = struct.unpack_from("<H", main, 0x0A)
    if mark != _WORD_MARK or version < _WORD_97 or flags & _FLAGS_PROTECTED:
        raise DocTextError("незвична версія або захист паролем")
    table = container.get_named_stream("1Table" if flags & _FLAG_SECOND_TABLE else "0Table")
    if not table:
        raise DocTextError("немає переліку шматків тексту")
    length, = struct.unpack_from("<i", main, 0x4C)
    start, size = struct.unpack_from("<II", main, 0x01A2)
    return "".join(_pieces(main, table[start:start + size], length))


def _pieces(main, clx, length):
    position = 0
    while clx[position] == 1:  # зміни форматування перед переліком
        position += 3 + struct.unpack_from("<H", clx, position + 1)[0]
    if clx[position] != 2:
        raise DocTextError("немає переліку шматків тексту")
    size, = struct.unpack_from("<I", clx, position + 1)
    position += 5
    count = (size - 4) // 12
    bounds = struct.unpack_from(f"<{count + 1}i", clx, position)
    if bounds[-1] < length:
        raise DocTextError("перелік шматків тексту неповний")
    position += 4 * (count + 1)
    for index in range(count):
        letters = min(bounds[index + 1], length) - bounds[index]
        if letters <= 0:
            return
        place, = struct.unpack_from("<I", clx, position + 8 * index + 2)
        if place & _COMPRESSED:
            place, width, encoding = (place & ~_COMPRESSED) // 2, 1, "cp1252"
        else:
            width, encoding = 2, "utf-16-le"
        piece = main[place:place + letters * width]
        if len(piece) != letters * width:
            raise DocTextError("файл обірвано")
        yield piece.decode(encoding, errors="replace")


def _without_field_codes(text):
    """Поле Word (дата, посилання ...) - "\\x13 код \\x14 результат \\x15": лишається результат."""
    kept, inside_code = [], []
    for part in _FIELD_PARTS_RE.split(text):
        if part == "\x13":
            inside_code.append(True)
        elif part == "\x14":
            if inside_code:
                inside_code[-1] = False
        elif part == "\x15":
            if inside_code:
                inside_code.pop()
        elif not any(inside_code):
            kept.append(part)
    return "".join(kept)
