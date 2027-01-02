"""Текст і таблиці PDF з текстовим шаром (pdfplumber) - рапорти й відомості,
збережені з Word чи Excel.

Сторінка-скан розпізнається (content/ocr_engine.py):
- на ній велике зображення (не менше _SCAN_IMAGE_SHARE площі) - скан чи фото,
  навіть якщо сканер додав свій текстовий шар: у ньому немає ліній таблиць;
- або її текст непридатний: серед літер кирилиці менше _MIN_CYRILLIC_SHARE чи
  більше _MAX_UNKNOWN_SHARE знаків "?"/"�", або тексту немає зовсім. Реальний
  випадок: PDF зі сканера Canon має власний текстовий шар, але там суміш
  латинських двійників і "?" замість українських слів ("Ha", "PA:Π").
Коротка сторінка без зображення (продовження таблиці на один рядок) - текст.

page_has_text - суворіша перевірка (щонайменше _MIN_CYRILLIC_LETTERS літер):
чи текст сам по собі схожий на документ."""

import re

_MIN_CYRILLIC_LETTERS = 50
_MIN_CYRILLIC_SHARE = 0.85
_SCAN_IMAGE_SHARE = 0.5
_MAX_UNKNOWN_SHARE = 0.05
_CYRILLIC_RE = re.compile(r"[А-Яа-яІіЇїЄєҐґ]")
_LATIN_RE = re.compile(r"[A-Za-z]")
# Слова одного рядка: верх у межах стількох пунктів.
_LINE_TOLERANCE = 3


def _clean_text(text, min_letters):
    text = text or ""
    letters = len(_CYRILLIC_RE.findall(text))
    latin = len(_LATIN_RE.findall(text))
    unknown = text.count("?") + text.count("�")
    return (letters >= min_letters and letters >= _MIN_CYRILLIC_SHARE * (letters + latin)
            and unknown <= _MAX_UNKNOWN_SHARE * max(letters, 1))


def page_has_text(text):
    """Чи текст сторінки придатний (а не скан чи зіпсований текстовий шар)."""
    return _clean_text(text, _MIN_CYRILLIC_LETTERS)


def is_scan_page(text, image_share):
    """Чи сторінку треба розпізнавати: image_share - частка площі сторінки під
    зображеннями (0..1)."""
    if image_share >= _SCAN_IMAGE_SHARE:
        return True
    return not _clean_text(text, 1)


def _image_share(page):
    width, height = float(page.width), float(page.height)
    covered = 0.0
    for image in page.images:
        x0, x1 = max(float(image["x0"]), 0.0), min(float(image["x1"]), width)
        top, bottom = max(float(image["top"]), 0.0), min(float(image["bottom"]), height)
        if x1 > x0 and bottom > top:
            covered += (x1 - x0) * (bottom - top)
    return min(covered / (width * height), 1.0) if width and height else 0.0


def _inside(word, bbox):
    x0, top, x1, bottom = bbox
    cx = (word["x0"] + word["x1"]) / 2
    cy = (word["top"] + word["bottom"]) / 2
    return x0 <= cx <= x1 and top <= cy <= bottom


def _text_lines(words):
    """Слова поза таблицями -> [(верх, рядок)] за порядком читання."""
    lines = []
    for word in sorted(words, key=lambda w: (round(w["top"]), w["x0"])):
        if lines and abs(lines[-1][0] - word["top"]) <= _LINE_TOLERANCE:
            lines[-1][1].append(word)
        else:
            lines.append((word["top"], [word]))
    return [(top, " ".join(w["text"] for w in sorted(line, key=lambda w: w["x0"]))) for top, line in lines]


def _clean_cell(value):
    return " ".join(str(value).split()) if value is not None else ""


def pdf_blocks(path):
    """Блоки PDF у порядку читання: ("text", рядок), ("table", [[клітинка]])
    чи ("scan", номер сторінки) - сторінка без придатного тексту. Клітинки
    таблиць - рядки без переносів ("" для порожніх)."""
    import pdfplumber
    blocks = []
    with pdfplumber.open(path) as pdf:
        for number, page in enumerate(pdf.pages):
            if is_scan_page(page.extract_text() or "", _image_share(page)):
                blocks.append(("scan", number))
                continue
            tables = page.find_tables()
            items = []
            for table in tables:
                rows = [[_clean_cell(cell) for cell in row] for row in table.extract()]
                items.append((table.bbox[1], 1, ("table", rows)))
            words = [word for word in page.extract_words() if not any(_inside(word, t.bbox) for t in tables)]
            items.extend((top, 0, ("text", line)) for top, line in _text_lines(words))
            blocks.extend(item for _top, _order, item in sorted(items, key=lambda item: (item[0], item[1])))
    return blocks


def scan_pages(blocks):
    """Номери сторінок-сканів з pdf_blocks."""
    return [value for kind, value in blocks if kind == "scan"]
