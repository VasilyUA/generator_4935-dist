"""Мінімальні PDF для тестів: кирилиця текстовим шаром і таблиці з лініями.

Шрифт - стандартний Helvetica з /Differences: кожна некодована ASCII літера
отримує код 128+ і гліф uniXXXX. pdfminer (pdfplumber) за такою назвою гліфа
відновлює Unicode, тож текст читається, хоч гліфів кирилиці у шрифту й немає
(для тестів читання це байдуже). Ширини всіх знаків однакові (_CHAR_WIDTH), щоб
слова й клітинки мали передбачувані межі."""

_PAGE_WIDTH = 595
_PAGE_HEIGHT = 842
_CHAR_WIDTH = 500  # тисячні кегля


def text(x, y, value, size=10):
    """Рядок тексту: x, y - від верхнього лівого кута сторінки (пункти)."""
    return ("text", x, y, value, size)


def table(x, y, column_widths, rows, row_height=18, size=9):
    """Таблиця з лініями: rows - список рядків клітинок (текст)."""
    return ("table", x, y, column_widths, rows, row_height, size)


def image(x, y, width, height):
    """Сіре зображення (як скан) у прямокутнику: x, y - верхній лівий кут."""
    return ("image", x, y, width, height)


def _encoding(pages):
    extra = sorted({ch for page in pages for item in page for ch in _item_texts(item) if ord(ch) > 126})
    if len(extra) > 128:
        raise ValueError("забагато різних не-ASCII знаків для одного шрифту")
    return {ch: 128 + index for index, ch in enumerate(extra)}


def _item_texts(item):
    if item[0] == "text":
        return item[3]
    if item[0] == "image":
        return ""
    return "".join(cell for row in item[4] for cell in row)


def _pdf_string(value, encoding):
    out = []
    for ch in value:
        code = encoding.get(ch, ord(ch))
        if ch in "\\()":
            out.append("\\" + ch)
        elif code > 126 or code < 32:
            out.append(f"\\{code:03o}")
        else:
            out.append(ch)
    return "(" + "".join(out) + ")"


def _text_op(x, y, value, size, encoding):
    baseline = _PAGE_HEIGHT - y - size
    return f"BT /F1 {size} Tf {x:.2f} {baseline:.2f} Td {_pdf_string(value, encoding)} Tj ET"


def _content(page, encoding):
    ops = []
    for item in page:
        if item[0] == "text":
            _kind, x, y, value, size = item
            ops.append(_text_op(x, y, value, size, encoding))
            continue
        if item[0] == "image":
            _kind, x, y, width, height = item
            ops.append(f"q {width:.2f} 0 0 {height:.2f} {x:.2f} {_PAGE_HEIGHT - y - height:.2f} cm /Im1 Do Q")
            continue
        _kind, x, y, widths, rows, row_height, size = item
        for row_index, row in enumerate(rows):
            top = y + row_index * row_height
            left = x
            for column_index, width in enumerate(widths):
                bottom = _PAGE_HEIGHT - top - row_height
                ops.append(f"{left:.2f} {bottom:.2f} {width:.2f} {row_height:.2f} re S")
                value = row[column_index] if column_index < len(row) else ""
                if value:
                    ops.append(_text_op(left + 3, top + (row_height - size) / 2, value, size, encoding))
                left += width
    return "\n".join(ops).encode("latin-1")


def make_pdf(path, pages):
    """Пише PDF: pages - список сторінок, кожна - список text(...) і table(...).
    Порожня сторінка (без тексту) - як скан."""
    encoding = _encoding(pages)
    differences = " ".join(f"{code} /uni{ord(ch):04X}" for ch, code in sorted(encoding.items(), key=lambda kv: kv[1]))
    widths = " ".join(str(_CHAR_WIDTH) for _ in range(32, 256))
    objects = [
        b"<< /Type /Catalog /Pages 2 0 R >>",
        None,  # Pages - після сторінок
        (f"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding << /Type /Encoding "
         f"/BaseEncoding /WinAnsiEncoding /Differences [{differences}] >> /FirstChar 32 /LastChar 255 "
         f"/Widths [{widths}] >>").encode("latin-1"),
        (b"<< /Type /XObject /Subtype /Image /Width 2 /Height 2 /ColorSpace /DeviceGray "
         b"/BitsPerComponent 8 /Length 4 >>\nstream\n\x80\x80\x80\x80\nendstream"),
    ]
    kids = []
    for page in pages:
        content = _content(page, encoding)
        objects.append(b"<< /Length " + str(len(content)).encode() + b" >>\nstream\n" + content + b"\nendstream")
        content_ref = len(objects)
        objects.append((f"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 {_PAGE_WIDTH} {_PAGE_HEIGHT}] "
                        f"/Resources << /Font << /F1 3 0 R >> /XObject << /Im1 4 0 R >> >> "
                        f"/Contents {content_ref} 0 R >>").encode())
        kids.append(f"{len(objects)} 0 R")
    objects[1] = f"<< /Type /Pages /Kids [{' '.join(kids)}] /Count {len(kids)} >>".encode()

    data = bytearray(b"%PDF-1.4\n")
    offsets = []
    for number, body in enumerate(objects, start=1):
        offsets.append(len(data))
        data += f"{number} 0 obj\n".encode() + body + b"\nendobj\n"
    xref = len(data)
    data += f"xref\n0 {len(objects) + 1}\n0000000000 65535 f \n".encode()
    for offset in offsets:
        data += f"{offset:010d} 00000 n \n".encode()
    data += f"trailer\n<< /Size {len(objects) + 1} /Root 1 0 R >>\nstartxref\n{xref}\n%%EOF\n".encode()
    with open(path, "wb") as target:
        target.write(bytes(data))
    return path
