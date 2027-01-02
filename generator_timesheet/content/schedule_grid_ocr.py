"""Відомість РОП-ВОП зі скану чи фото: позначки по клітинках таблиці.

Уся сторінка розпізнається (ocr_engine.recognize_document, з кешем) лише для
того, щоб знайти заголовок днів (1..31) і ПІБ людей. Позначку кожної
клітинки розпізнано окремо, збільшеною втричі (ocr_engine.recognize_cell):
на всій сторінці короткі "воп"/"роп" у вузьких клітинках читаються погано.

Сітка таблиці - за лініями (OpenCV). Кожна лінія - відрізки з нахилом
(cv2.fitLine), зібрані в одну пряму, тож злегка перекошений скан чи фото не
заважає, а рядки й колонки нумеруються однаково по всій сторінці.

Однакові позначки однієї відомості написано однаково, тож клітинки
групуються за схожістю зображення (косинус >= _SAME_MARK), а мітка групи -
голосування розпізнаних клітинок. Клітинка без певної мітки - нечитана (на
аркуші - сіра "?"), а не розбіжність.

Перевірено на реальних відомостях (локально, 15.12.2026): 2 PDF, перетворені
на скани 200 dpi, - 308 з 308 клітинок; скан EPSON - 56 з 56."""

import base64
import json
import os
import re
from collections import Counter
from dataclasses import dataclass, field
from statistics import median

import numpy as np

from content.ocr_engine import (
    REC_MODEL_FILE_NAME,
    OcrBox,
    cache_dir_for,
    document_page_images,
    file_digest,
    fold,
    recognize_cell,
    recognize_document,
    rotated,
)
from content.unit_documents import PersonIndex, ratio

MARKS = ("воп", "роп", "тмп", "тот", "х")
_GRID_CACHE_VERSION = 1
# Частка темних точок клітинки, з якої в ній щось написано.
_MIN_INK = 0.03
_SAME_MARK = 0.85
_MARK_RATIO = 0.5
_LABEL_SHARE = 0.5
_FEATURE_SIZE = (24, 12)
# Стиснені фото (Signal - до ~2000 точок) збільшуються до розміру A4 при 300 dpi.
_MIN_LONG_SIDE = 3000
_TARGET_LONG_SIDE = 3508
_DAY_RE = re.compile(r"^\d{1,2}$")
_MIN_DAY_VOTES = 3


@dataclass
class ScanSchedule:
    """Позначки відомості зі скану:
    - marks - {(Person.key, день): позначка з MARKS};
    - unreadable - {(Person.key, день)}: у клітинці щось є, але певної мітки немає;
    - people - {key: Person} - люди, чиї рядки знайдено;
    - manual_rows - рядки з позначками, де людину не впізнано: (текст, дні з позначками);
    - text - весь розпізнаний текст (місяць у заголовку);
    - reason - чому не прочитано (немає сітки чи заголовка днів)."""
    marks: dict = field(default_factory=dict)
    unreadable: set = field(default_factory=set)
    people: dict = field(default_factory=dict)
    manual_rows: list = field(default_factory=list)
    text: str = ""
    reason: str = ""


@dataclass
class _Line:
    """Пряма таблиці: координата position у точці ref (y при x = ref для
    горизонтальної, x при y = ref для вертикальної), нахил slope, межі
    відрізків start..end уздовж лінії."""
    position: float
    slope: float
    ref: float
    start: float
    end: float

    def at(self, t):
        return self.position + self.slope * (t - self.ref)


@dataclass
class _Cell:
    key: str
    day: int
    cache_key: str
    reading: str = ""
    feature: object = None
    label: str = None


# ---------------------------------------------------------------- сітка


def _segments(mask, horizontal, min_length):
    """Відрізки ліній маски: (координата, точка вздовж, нахил, початок, кінець)."""
    import cv2
    result = []
    for contour in cv2.findContours(mask, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)[0]:
        x, y, width, height = cv2.boundingRect(contour)
        if (width if horizontal else height) < min_length:
            continue
        vx, vy, x0, y0 = (float(value) for value in cv2.fitLine(contour, cv2.DIST_L2, 0, 0.01, 0.01).flatten())
        if horizontal:
            result.append((y0, x0, vy / vx if abs(vx) > 1e-6 else 0.0, x, x + width))
        else:
            result.append((x0, y0, vx / vy if abs(vy) > 1e-6 else 0.0, y, y + height))
    return result


def _merge(segments, ref, gap, min_total):
    """Відрізки однієї прямої (близькі в точці ref) -> _Line, за порядком."""
    items = sorted((position + slope * (ref - along), slope, start, end)
                   for position, along, slope, start, end in segments)
    lines, group = [], []

    def flush():
        weights = [max(end - start, 1) for _p, _s, start, end in group]
        if sum(weights) < min_total:
            return
        total = float(sum(weights))
        lines.append(_Line(
            position=sum(p * w for (p, _s, _a, _b), w in zip(group, weights)) / total,
            slope=sum(s * w for (_p, s, _a, _b), w in zip(group, weights)) / total,
            ref=ref, start=min(item[2] for item in group), end=max(item[3] for item in group),
        ))

    for item in items:
        if group and item[0] - group[-1][0] > gap:
            flush()
            group = []
        group.append(item)
    if group:
        flush()
    return lines


def _grid(gray):
    """(бінарне зображення, горизонтальні _Line, вертикальні _Line)."""
    import cv2
    height, width = gray.shape
    binary = cv2.adaptiveThreshold(gray, 255, cv2.ADAPTIVE_THRESH_MEAN_C, cv2.THRESH_BINARY_INV, 31, 15)
    vertical = cv2.morphologyEx(binary, cv2.MORPH_OPEN,
                                cv2.getStructuringElement(cv2.MORPH_RECT, (1, max(15, height // 60))))
    horizontal = cv2.morphologyEx(binary, cv2.MORPH_OPEN,
                                  cv2.getStructuringElement(cv2.MORPH_RECT, (max(15, width // 80), 1)))
    rows = _merge(_segments(horizontal, True, width * 0.04), width / 2, max(6.0, height / 400), width * 0.1)
    columns = _merge(_segments(vertical, False, height * 0.04), height / 2, max(6.0, width / 400), height * 0.04)
    return binary, rows, columns


def _index_of(bounds, value):
    for index in range(len(bounds) - 1):
        if bounds[index] <= value < bounds[index + 1]:
            return index
    return None


def _row_of(rows, x, y):
    return _index_of([line.at(x) for line in rows], y)


def _column_of(columns, x, y):
    return _index_of([line.at(y) for line in columns], x)


def _cell_box(rows, columns, row, col):
    """(x0, y0, x1, y1) клітинки між лініями row/row+1 і col/col+1."""
    y_guess = (rows[row].position + rows[row + 1].position) / 2
    x_mid = (columns[col].at(y_guess) + columns[col + 1].at(y_guess)) / 2
    y0, y1 = rows[row].at(x_mid), rows[row + 1].at(x_mid)
    y_mid = (y0 + y1) / 2
    return columns[col].at(y_mid), y0, columns[col + 1].at(y_mid), y1


def _day_columns(words, rows, columns):
    """(рядок заголовка днів, {день: колонка}) чи (None, {}). Рядок заголовка
    - той, де найбільше чисел 1..31; колонки решти днів - підряд."""
    found = []
    for word in words:
        text = word.text.strip()
        if not _DAY_RE.match(text) or not 1 <= int(text) <= 31:
            continue
        row, col = _row_of(rows, word.cx, word.cy), _column_of(columns, word.cx, word.cy)
        if row is not None and col is not None:
            found.append((row, col, int(text)))
    if not found:
        return None, {}
    header_row = Counter(row for row, _col, _day in found).most_common(1)[0][0]
    offset, votes = Counter(col - day for row, col, day in found if row == header_row).most_common(1)[0]
    if votes < _MIN_DAY_VOTES:
        return None, {}
    return header_row, {day: day + offset for day in range(1, 32) if 0 <= day + offset < len(columns) - 1}


# ---------------------------------------------------------------- клітинки


def _ink(binary, box):
    x0, y0, x1, y1 = box
    pad = max(2, int((x1 - x0) * 0.08))
    x0, y0, x1, y1 = int(x0 + pad), int(y0 + pad), int(x1 - pad), int(y1 - pad)
    if x1 <= x0 or y1 <= y0:
        return None, 0.0
    crop = binary[max(y0, 0):max(y1, 0), max(x0, 0):max(x1, 0)]
    if crop.size == 0:
        return None, 0.0
    return (x0, y0, x1, y1), float(crop.mean()) / 255


def _feature(binary_crop):
    import cv2
    ys, xs = np.where(binary_crop > 0)
    if not len(xs):
        return None
    tight = binary_crop[ys.min():ys.max() + 1, xs.min():xs.max() + 1].astype(np.float32)
    feature = cv2.resize(tight, _FEATURE_SIZE, interpolation=cv2.INTER_AREA).flatten()
    norm = float(np.linalg.norm(feature))
    return feature / norm if norm else feature


def _read_cell(rgb, box):
    import cv2
    x0, y0, x1, y1 = box
    crop = cv2.copyMakeBorder(rgb[y0:y1, x0:x1], 10, 10, 10, 10, cv2.BORDER_CONSTANT, value=(255, 255, 255))
    crop = cv2.resize(crop, None, fx=3, fy=3, interpolation=cv2.INTER_CUBIC)
    text, _score = recognize_cell(np.ascontiguousarray(crop[:, :, ::-1]))
    return re.sub(r"[^а-я]", "", fold(text))


def _pack(feature):
    return base64.b64encode(np.round(feature * 255).astype(np.uint8).tobytes()).decode("ascii")


def _unpack(text):
    feature = np.frombuffer(base64.b64decode(text), dtype=np.uint8).astype(np.float32)
    norm = float(np.linalg.norm(feature))
    return feature / norm if norm else feature


def _cache_path(cache_dir, digest):
    return os.path.join(cache_dir, f"{digest[:40]}-grid.json")


def _load_cache(cache_dir, digest):
    try:
        with open(_cache_path(cache_dir, digest), encoding="utf-8") as source:
            data = json.load(source)
    except (OSError, ValueError):
        return {}
    if data.get("version") != _GRID_CACHE_VERSION or data.get("model") != REC_MODEL_FILE_NAME:
        return {}
    return data.get("cells", {})


def _store_cache(cache_dir, digest, cells):
    try:
        os.makedirs(cache_dir, exist_ok=True)
        with open(_cache_path(cache_dir, digest), "w", encoding="utf-8") as target:
            json.dump({"version": _GRID_CACHE_VERSION, "model": REC_MODEL_FILE_NAME, "cells": cells}, target)
    except OSError:
        pass  # кеш - лише прискорення


def mark_of(reading):
    """Позначка з MARKS, найближча до розпізнаного тексту, чи None."""
    if not reading:
        return None
    best = max(MARKS, key=lambda mark: ratio(reading, mark))
    return best if ratio(reading, best) >= _MARK_RATIO else None


def label_cells(cells):
    """Мітки клітинок: групи схожих зображень голосують розпізнаними
    позначками. Мітка групи береться, якщо за неї не менше _LABEL_SHARE
    клітинок групи; інакше - лише точно прочитана позначка самої клітинки."""
    groups = []
    for cell in cells:
        best = max(groups, key=lambda group: float(group["centroid"] @ cell.feature), default=None)
        if best is not None and float(best["centroid"] @ cell.feature) >= _SAME_MARK:
            best["cells"].append(cell)
            centroid = np.mean([member.feature for member in best["cells"]], axis=0)
            best["centroid"] = centroid / (np.linalg.norm(centroid) or 1)
        else:
            groups.append({"cells": [cell], "centroid": cell.feature})
    for group in groups:
        votes = Counter(mark for mark in (mark_of(cell.reading) for cell in group["cells"]) if mark)
        label, count = votes.most_common(1)[0] if votes else (None, 0)
        sure = label is not None and count >= _LABEL_SHARE * len(group["cells"])
        for cell in group["cells"]:
            cell.label = label if sure else (cell.reading if cell.reading in MARKS else None)
    return cells


# ---------------------------------------------------------------- сторінка


def _row_text(words):
    return " ".join(word.text for word in sorted(words, key=lambda word: word.x0))


def _table_rows(rows, columns, days, header_row):
    """Рядки сітки з людьми: під заголовком днів і до нижнього краю колонок
    днів (нижче - підпис)."""
    day_lines = sorted({col for col in days.values()} | {col + 1 for col in days.values()})
    bottom = median(columns[col].end for col in day_lines)
    result = []
    for row in range(header_row + 1, len(rows) - 1):
        box = _cell_box(rows, columns, row, min(days.values()))
        if (box[1] + box[3]) / 2 > bottom:
            break
        result.append(row)
    return result


def _people_by_row(index, rows_words):
    """{рядок: Person} за словами кожного рядка таблиці ({рядок: [OcrBox]}).
    Людина дістається одному рядку - з найкращим збігом. Слова поза таблицею
    не враховуються: під нею той самий ПІБ буває в підписі й переважує рядок,
    де прізвище прочитано з помилкою (реальний випадок: людина сама підписала
    відомість, а її позначок за останні дні не бачили)."""
    best = {}
    for row, words in rows_words.items():
        for person, _box, score in index.find_in_words(words):
            if person.key not in best or best[person.key][0] < score:
                best[person.key] = (score, row, person)
    return {row: person for _score, row, person in sorted(best.values(), key=lambda item: item[0])}


def _scaled(words, scale):
    if scale == 1:
        return list(words)
    return [OcrBox(word.text, word.x0 * scale, word.y0 * scale, word.x1 * scale, word.y1 * scale, word.score)
            for word in words]


def _page_cells(image, page, number, index, result, cached, fresh):
    """Клітинки людей однієї сторінки (_Cell) + рядки для ручної перевірки."""
    import cv2
    rgb = np.array(rotated(image, page.rotation).convert("RGB"))
    scale = 1.0
    if max(rgb.shape[:2]) < _MIN_LONG_SIDE:
        scale = _TARGET_LONG_SIDE / max(rgb.shape[:2])
        rgb = cv2.resize(rgb, None, fx=scale, fy=scale, interpolation=cv2.INTER_CUBIC)
    binary, rows, columns = _grid(cv2.cvtColor(rgb, cv2.COLOR_RGB2GRAY))
    words = _scaled(page.words, scale)
    header_row, days = _day_columns(words, rows, columns)
    if header_row is None:
        return None

    rows_words = {row: [word for word in words if _row_of(rows, word.cx, word.cy) == row]
                  for row in _table_rows(rows, columns, days, header_row)}
    people_rows = _people_by_row(index, rows_words)

    cells = []
    for row, row_words in rows_words.items():
        inked = []
        for day, col in sorted(days.items()):
            box, ink = _ink(binary, _cell_box(rows, columns, row, col))
            if box is not None and ink >= _MIN_INK:
                inked.append((day, col, box))
        person = people_rows.get(row)
        if person is None:
            if inked:
                result.manual_rows.append((_row_text(row_words), {day for day, _col, _box in inked}))
            continue
        result.people[person.key] = person
        for day, col, box in inked:
            cache_key = f"{number}:{row}:{col}"
            if cache_key in cached:
                reading, feature = cached[cache_key][0], _unpack(cached[cache_key][1])
            else:
                x0, y0, x1, y1 = box
                feature = _feature(binary[y0:y1, x0:x1])
                if feature is None:
                    continue
                reading = _read_cell(rgb, box)
                fresh[cache_key] = [reading, _pack(feature)]
            cells.append(_Cell(person.key, day, cache_key, reading, feature))
    return cells


def read_schedule_scan(path, people, cache_dir=None, page_numbers=None):
    """ScanSchedule файлу path (скан PDF, фото, Word із фото). people -
    кандидати (unit_documents.Person): спершу люди БЧС підрозділу, потім ОБЛІК.
    Кидає ocr_engine.OcrUnavailable, якщо розпізнавання недоступне."""
    cache_dir = cache_dir or cache_dir_for(path)
    pages = recognize_document(path, cache_dir=cache_dir, page_numbers=page_numbers)
    result = ScanSchedule(text="\n".join(page.text for _number, page in pages))
    digest = file_digest(path)
    cached = _load_cache(cache_dir, digest)
    fresh = {}
    index = PersonIndex(people)
    by_number = dict(pages)
    cells, grids = [], 0
    for number, image in document_page_images(path, [number for number, _page in pages]):
        page = by_number.get(number)
        if page is None:
            continue
        page_cells = _page_cells(image, page, number, index, result, cached, fresh)
        if page_cells is not None:
            grids += 1
            cells.extend(page_cells)
    if fresh:
        _store_cache(cache_dir, digest, {**cached, **fresh})
    if not grids:
        result.reason = "на скані не знайдено таблиці з днями 1..31"
        return result
    for cell in label_cells([cell for cell in cells if cell.feature is not None]):
        if cell.label is None:
            result.unreadable.add((cell.key, cell.day))
        else:
            result.marks[(cell.key, cell.day)] = cell.label
    return result
