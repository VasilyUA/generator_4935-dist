"""Звірка витягів з ЖБД (output/logwar) із самими ЖБД за ті самі дати.

Порівнюється лише текст пунктів 4, 5 і 6 витягів (рішення користувача): решти
тексту ЖБД (обстановка, вильоти, втрати...) у витягах немає, вона не
перевіряється. Абзаци витягу й ЖБД зіставляються один до одного (compare_day),
а чим відрізняються зіставлені - text_changes.py.

Модуль не імпортує constants (той питає місяць) - його запускає .bat з теки
витягів (checker_log_war/launcher.py).
"""
import os
import re
from bisect import bisect_left
from collections import Counter
from dataclasses import dataclass, field
from datetime import datetime
from difflib import SequenceMatcher

from docx import Document

from checker_log_war.text_changes import SMALL, changes_between, normalize, only_people, shown, words

# "Витяг з ЖБД для БР - №450 05.11.2026 ЩОДЕННА.docx" (formatting/docx_utils.py::
# save_combat_log_extract_war); номера ще може не бути: "- № 05.11.2026 ЩОДЕННА".
EXTRACT_FILENAME_RE = re.compile(
    r"^Витяг з ЖБД для БР - (?:№(?P<number>\S*)\s+)?(?P<date>\d{2}\.\d{2}\.\d{4})\s*(?P<kind>.*?)\.docx$",
    re.IGNORECASE,
)
# "ЖБД 05.11.2026.docx" - як користувач називає файли журналу (шаблон, "~$"-файли
# Word і старі .doc сюди не підходять).
LOG_WAR_FILENAME_RE = re.compile(r"^ЖБД\s+(\d{2}\.\d{2}\.\d{4})\.docx$", re.IGNORECASE)

POINTS = (4, 5, 6)

# Пункт верхнього рівня: "5. Рішення командира..." (після крапки - пробіл і буква).
_TOP_HEADING_RE = re.compile(r"^\s*(\d{1,2})\.\s+(?=[^\d\s])")
# Підпункт: "5.1 Відправленні телеграми...", "6.1.3. Застосування..." - на ньому
# текст пункту закінчується (дати "13.11.2026 ..." і час "14.35 ..." не підходять).
_SUB_HEADING_RE = re.compile(r"^\s*(\d{1,2})((?:\.\d{1,2}){1,2})\.?\s+(?=[^\d\s])")

_SKIPPED_LINES = {"", "...", "."}

# "На виконання бойового розпорядження ... №560 від 16.12.2026, здійснити:" - перший
# рядок тексту БР.
_ORDER_LINE_RE = re.compile(r"№\s*\S*\s*від\s+\d{2}\.\d{2}\.\d{4}.*:$")
# "№ від 25.12.2026" - номера БР у витязі ще немає.
_NO_NUMBER_RE = re.compile(r"№\s*(від\s+\d{2}\.\d{2}\.\d{4})")

# "НГБС. Забезпечити ..." - абзац, що починається назвою підрозділу чи посади з крапкою.
_NAMED_PARAGRAPH_RE = re.compile(r"^[^\W\d_][\w'\-]{1,9}\.\s")

# Схожість, від якої абзац ЖБД вважається тим самим абзацом, лише зміненим.
SIMILAR = 0.6
# Те саме, коли обидва абзаци починаються тим самим словом ("рвп ...", "мп. ...").
SIMILAR_SAME_START = 0.45
# Абзац, знайдений в іншому пункті, має бути майже таким самим: схожі тексти (той
# самий підрозділ у пунктах 5 і 6) є завжди.
VERY_SIMILAR = 0.9
_CANDIDATES_TO_SCORE = 6


@dataclass
class Paragraph:
    """Абзац документа: text - як у файлі, norm - для порівняння (text_changes.py),
    place - пункт, у якому він стоїть ("5", "5.1", "" - до пунктів)."""
    text: str
    norm: str
    place: str
    heading: bool = False


@dataclass
class DocumentPoints:
    points: dict          # {номер пункту: [Paragraph тексту пункту до першого підпункту]}
    headings: dict        # {номер пункту: текст заголовка}
    paragraphs: list      # усі абзаци документа по порядку (без порожніх)


def read_cell_paragraphs(path):
    """Абзаци документа по порядку. Весь текст ЖБД і витягу стоїть у клітинках
    таблиці - тож клітинки (об'єднана клітинка - один раз), а якщо таблиць немає -
    звичайні абзаци."""
    doc = Document(path)
    texts = []
    for table in doc.tables:
        for row in table.rows:
            seen = set()
            for cell in row.cells:
                if id(cell._tc) in seen:
                    continue
                seen.add(id(cell._tc))
                texts.extend(_lines(cell.paragraphs))
    return texts or _lines(doc.paragraphs)


def _lines(paragraphs):
    """Тексти абзаців; розрив рядка (Shift+Enter) - теж окремий абзац."""
    return [line for paragraph in paragraphs for line in paragraph.text.split("\n")]


def split_points(texts):
    """Розкладає абзаци на пункти. Нумерований список у тексті ("1. солдат ...",
    "2. солдат ..." всередині пункту 6) - не заголовки: номер пункту лише росте, а
    наступний номер списку (7 після 6) - продовження списку. Рядок із самих людей -
    продовження попереднього абзацу: у ЖБД їх часто пишуть стовпчиком, а у витязі
    вони стоять в абзаці свого підрозділу."""
    points, headings, paragraphs = {}, {}, []
    current = 0
    collecting = None
    place = ""
    list_number = None
    for text in texts:
        norm = normalize(text)
        top = _TOP_HEADING_RE.match(text)
        if top:
            number = int(top.group(1))
            if number > current and not (list_number is not None and number == list_number + 1):
                current, collecting, place, list_number = number, number, str(number), None
                headings[number] = text.strip()
                points.setdefault(number, [])
                paragraphs.append(Paragraph(text, norm, place, heading=True))
                continue
            list_number = number
        else:
            sub = _SUB_HEADING_RE.match(text)
            if sub and current and int(sub.group(1)) >= current:
                collecting, place, list_number = None, sub.group(1) + sub.group(2), None
                paragraphs.append(Paragraph(text, norm, place, heading=True))
                continue
        if norm in _SKIPPED_LINES:
            continue
        if paragraphs and not paragraphs[-1].heading and only_people(norm):
            paragraphs[-1].text += f" {text}"
            paragraphs[-1].norm += f" {norm}"
            continue
        paragraphs.append(Paragraph(text, norm, place))
        if collecting is not None:
            points[collecting].append(paragraphs[-1])
    return DocumentPoints(points, headings, paragraphs)


def has_order_line(texts):
    """Чи починається текст пункту рядком "На виконання ... №560 від ..., здійснити:"."""
    return len(texts) > 1 and bool(_ORDER_LINE_RE.search(texts[0]))


@dataclass
class ExtractFile:
    path: str
    name: str
    date: datetime
    label: str            # "№450 ЩОДЕННА"
    points: dict          # {4: [текст абзацу, як у файлі, ...], 5: [...], 6: [...]}


def _extract_label(match):
    parts = [f"№{match.group('number')}" if match.group("number") else "", match.group("kind").strip()]
    return " ".join(part for part in parts if part) or "без номера"


def read_extracts(folder, warn=print):
    """Витяги з ЖБД у теці folder (без підтек), відсортовані за датою й назвою."""
    extracts = []
    for name in sorted(os.listdir(folder)):
        match = EXTRACT_FILENAME_RE.match(name)
        if not match or name.startswith("~$"):
            continue
        path = os.path.join(folder, name)
        try:
            document = split_points(read_cell_paragraphs(path))
        except Exception as error:
            warn(f"Не вдалось прочитати «{name}»: {_short_error(error)}")
            continue
        points = {point: [shown(paragraph.text) for paragraph in document.points.get(point, [])] for point in POINTS}
        if not any(points.values()):
            warn(f"У «{name}» немає тексту пунктів 4, 5 чи 6 - пропускаю.")
            continue
        date = datetime.strptime(match.group("date"), "%d.%m.%Y")
        extracts.append(ExtractFile(path, name, date, _extract_label(match), points))
    extracts.sort(key=lambda extract: (extract.date, extract.name))
    return extracts


def scan_log_war_folder(folder, warn=print):
    """{дата: шлях} файлів "ЖБД дд.мм.рррр.docx" у folder і підтеках."""
    result = {}
    for dirpath, dirnames, filenames in os.walk(folder):
        dirnames.sort()
        for name in sorted(filenames):
            match = LOG_WAR_FILENAME_RE.match(name)
            if not match:
                continue
            date = datetime.strptime(match.group(1), "%d.%m.%Y")
            path = os.path.join(dirpath, name)
            if date in result:
                warn(f"Два файли ЖБД за {match.group(1)} - беру {result[date]}, а {path} пропускаю.")
                continue
            result[date] = path
    return result


def _short_error(error):
    text = str(error).strip().splitlines()[0] if str(error).strip() else type(error).__name__
    lowered = text.lower()
    if "package not found" in lowered or "not a zip file" in lowered:
        return "це не документ Word (.docx) або файл пошкоджений"
    if "permission denied" in lowered:
        return "файл зайнятий іншою програмою"
    return text[:200]


class _Section:
    """Текст одного пункту ЖБД: усі абзаци поспіль і те, що з нього вже зіставлено
    з витягами. Місця (first, last) - номери слів."""

    def __init__(self, place, paragraphs):
        self.place = place
        self.words, self.bounds = [], []
        texts, offset, self._line_starts, self._line_ends = [], 0, {}, {}
        for paragraph in paragraphs:
            text = shown(paragraph.text)
            first = len(self.words)
            for word in words(text):
                word.start, word.end = word.start + offset, word.end + offset
                self.words.append(word)
            last = len(self.words)
            if last > first:
                self.bounds.append((first, last))
                self._line_starts[first], self._line_ends[last] = offset, offset + len(text)
            texts.append(text)
            offset += len(text) + 1
        self.text = " ".join(texts)
        self.norm = normalize(self.text)
        self.keys = [word.key for word in self.words]
        self._starts = [word.start for word in self.words]
        self._taken = [False] * len(self.words)
        self._free, self._counts = None, {}

    def take(self, first, last):
        self._taken[first:last] = [True] * (last - first)
        self._free = None

    def is_free(self, first, last):
        return not any(self._taken[first:last])

    def piece(self, first, last):
        """Текст слів first..last-1 разом зі знаками біля них."""
        start, end = self._line_starts.get(first), self._line_ends.get(last)
        if start is None:   # шматок починається посеред абзацу ЖБД
            start = self.words[first].start
            start -= len(self.norm[self.words[first - 1].end:start].split(" ")[-1])
        if end is None:
            end = self.words[last - 1].end
            end += len(self.norm[end:self.words[last].start].split(" ")[0])
        return self.text[start:end]

    def find(self, norm):
        """Місце тексту norm: (first, last); None - такого тексту немає або все
        знайдене вже зіставлено."""
        position = self.norm.find(norm) if norm else -1
        while position >= 0:
            end = position + len(norm)
            first, last = bisect_left(self._starts, position), bisect_left(self._starts, end)
            whole_words = self.norm[max(0, position - 1):position] in ("", " ") and self.norm[end:end + 1] in ("", " ")
            if whole_words and first < last and self.is_free(first, last):
                return first, last
            position = self.norm.find(norm, position + 1)
        return None

    def free(self):
        """Ще не зіставлені шматки абзаців: [(first, last)]."""
        if self._free is None:
            self._free = []
            for first, last in self.bounds:
                start = None
                for index in range(first, last + 1):
                    if index < last and not self._taken[index]:
                        start = index if start is None else start
                    elif start is not None:
                        self._free.append((start, index))
                        start = None
        return self._free

    def best(self, keys, least):
        """Найсхожіший на keys вільний шматок: (схожість, (first, last)) або (0, None).
        least - яка схожість ще потрібна: решту шматків порівнювати немає сенсу. Абзац
        витягу в ЖБД міг розірватись на два - тож пробуються й сусідні шматки разом."""
        pieces = self.free()
        pieces = pieces + [(a[0], b[1]) for a, b in zip(pieces, pieces[1:]) if a[1] == b[0]]
        wanted, rough = Counter(keys), []
        for piece in pieces:
            if piece not in self._counts:
                self._counts[piece] = Counter(self.keys[piece[0]:piece[1]])
            counts = self._counts[piece]
            overlap = sum(min(wanted[key], counts[key]) for key in wanted.keys() & counts.keys())
            if overlap * (2 - least) >= least * len(keys):   # більшої схожості, ніж від спільних слів, не буде
                rough.append((-overlap, piece[1] - piece[0], piece))
        best = (0.0, None)
        for _overlap, _length, (first, last) in sorted(rough)[:_CANDIDATES_TO_SCORE]:
            score, (start, end) = _score(self.keys[first:last], keys)
            if score > best[0] + 1e-9:
                best = (score, (first + start, first + end))
        return best

    def whole(self, window, others):
        """Шматок window разом з рештою свого абзацу ЖБД (зайве в ЖБД - теж різниця,
        напр. зайві прізвища в кінці), крім частин, де стоїть інший абзац витягу (у ЖБД
        абзаци злились в один)."""
        first, last = window
        start = next(bound[0] for bound in self.bounds if bound[0] <= first < bound[1])
        end = next(bound[1] for bound in self.bounds if bound[0] < last <= bound[1])
        while start < first and self._taken[start]:
            start += 1
        while end > last and self._taken[end - 1]:
            end -= 1
        if start < first and not _found_in(self.keys[start:first], others):
            first = start
        if end > last and not _found_in(self.keys[last:end], others):
            last = end
        return first, last


def _score(place_words, extract_words):
    """(схожість 0..1, (початок, кінець) шматка ЖБД, що відповідає абзацу витягу).
    Шматок, а не весь абзац: у ЖБД кілька абзаців витягу могли злитись в один."""
    if not place_words or not extract_words:
        return 0.0, (0, 0)
    blocks = [block for block in SequenceMatcher(None, place_words, extract_words, autojunk=False).get_matching_blocks()
              if block.size]
    if not blocks:
        return 0.0, (0, 0)
    # Випадкові збіги одного-двох слів далеко від решти - не частина цього абзацу.
    while len(blocks) > 1 and blocks[0].size <= 2 and blocks[1].a - (blocks[0].a + blocks[0].size) > 5:
        blocks.pop(0)
    while len(blocks) > 1 and blocks[-1].size <= 2 and blocks[-1].a - (blocks[-2].a + blocks[-2].size) > 5:
        blocks.pop()
    matched = sum(block.size for block in blocks)
    start = max(0, blocks[0].a - blocks[0].b)
    tail = len(extract_words) - (blocks[-1].b + blocks[-1].size)
    end = min(len(place_words), blocks[-1].a + blocks[-1].size + tail)
    return 2 * matched / (len(extract_words) + (end - start)), (start, end)


def _found_in(place_words, others):
    """Чи стоїть у шматку place_words ЖБД інший абзац витягу (з others)."""
    counts = Counter(place_words)
    for other in others:
        overlap = sum(min(count, counts[key]) for key, count in Counter(other).items())
        if overlap * 2 >= len(other) and _score(place_words, other)[0] >= SIMILAR:
            return True
    return False


CHANGED = "changed"      # абзац є у своєму пункті ЖБД, але текст відрізняється
MOVED = "moved"          # абзац є в ЖБД, але в іншому пункті (можливо, ще й змінений)
MISSING = "missing"      # абзацу в ЖБД немає
EXTRA = "extra"          # абзац ЖБД серед тексту витягу, якого у витязі немає

SAME = "same"            # текст пункту витягу в ЖБД такий самий
DIFFERENT = "different"  # є відмінності (findings)
ABSENT = "absent"        # тексту цього пункту витягу в ЖБД немає зовсім


@dataclass
class Finding:
    """Відмінність одного абзацу."""
    kind: str
    point: int
    extract_text: str = ""            # абзац витягу
    jbd_text: str = ""                # цей абзац у ЖБД
    changes: list = field(default_factory=list)   # [text_changes.Change]
    found_place: str = ""             # MOVED: пункт ЖБД, де абзац стоїть зараз
    after: str = ""                   # MISSING: абзац витягу, після якого дописати

    @property
    def small(self):
        """Лише великі літери чи розділові знаки."""
        return self.kind == CHANGED and all(change.kind in SMALL for change in self.changes)


@dataclass
class PointResult:
    """Один пункт одного витягу."""
    extract: ExtractFile
    point: int
    state: str
    paragraphs: int                   # скільки абзаців у витязі
    findings: list = field(default_factory=list)


@dataclass
class DayResult:
    date: datetime
    jbd_path: str
    extracts: list
    points: list = field(default_factory=list)    # [PointResult]
    error: str = ""

    @property
    def same(self):
        return all(result.state == SAME for result in self.points)

    @property
    def findings(self):
        """Усі відмінності дня по порядку (абзац, спільний для двох витягів, - один раз)."""
        found = []
        for result in self.points:
            found += [finding for finding in result.findings if not any(finding is other for other in found)]
        return found


class _Item:
    """Абзац витягу, якому шукається місце в ЖБД."""

    def __init__(self, point, text):
        self.point, self.text, self.norm = point, text, normalize(text)
        self.keys = [word.key for word in words(text)]
        self.section, self.place, self.score, self.finding = None, None, 0.0, None

    def settle(self, section, place, score=1.0):
        self.section, self.place, self.score = section, place, score
        section.take(*place)


def _same_start(section, place, item):
    return bool(item.keys) and section.keys[place[0]] == item.keys[0]


def _match_similar(section, items):
    """Знаходить абзацам items схожі абзаци пункту ЖБД - найсхожіші пари спершу, щоб
    один абзац ЖБД не дістався двом абзацам витягу."""
    waiting = {item: section.best(item.keys, SIMILAR_SAME_START) for item in items}
    while waiting:
        item = max(waiting, key=lambda candidate: waiting[candidate][0])
        score, window = waiting.pop(item)
        if window is None:
            break
        if not section.is_free(*window):   # шматок уже зіставлено з іншим - пошукати ще
            waiting[item] = section.best(item.keys, SIMILAR_SAME_START)
            continue
        if score < (SIMILAR_SAME_START if _same_start(section, window, item) else SIMILAR):
            continue
        item.settle(section, section.whole(window, [other.keys for other in waiting]), score)


def _match_order_line(section, item, body):
    """Перший рядок тексту БР ("На виконання ... №560 ...") - лише той, що стоїть просто
    перед його абзацами: такі самі рядки інших БР цього дня відрізняються тільки номером."""
    start = min(found.place[0] for found in body if found.section is section)
    before = [piece for piece in section.free() if piece[1] <= start][-2:]
    for first, last in reversed(before):
        score, _window = _score(section.keys[first:last], item.keys)
        if score >= SIMILAR:
            item.settle(section, (first, last), score)
            return


def _match_elsewhere(sections, item):
    """Той самий (чи майже той самий) абзац в іншому пункті ЖБД."""
    for section in sections:
        place = section.find(item.norm)
        if place:
            item.settle(section, place)
            return
    for section in sections:
        score, window = section.best(item.keys, VERY_SIMILAR)
        if score >= VERY_SIMILAR:
            item.settle(section, section.whole(window, []), score)
            return


def _finding(item):
    """Чим абзац витягу відрізняється від свого абзацу ЖБД (None - нічим)."""
    if item.section is None:
        return Finding(MISSING, item.point, item.text)
    jbd_text = item.section.piece(*item.place)
    compared = jbd_text
    for dated in _NO_NUMBER_RE.findall(item.text):   # номера у витязі ще немає - це не різниця
        compared = re.sub(rf"№\s*\S+\s*{re.escape(dated)}", f"№ {dated}", compared)
    changes = changes_between(compared, item.text)
    if item.section.place != str(item.point):
        return Finding(MOVED, item.point, item.text, jbd_text, changes, found_place=item.section.place)
    return Finding(CHANGED, item.point, item.text, jbd_text, changes) if changes else None


def _extra_paragraphs(section, point, items):
    """Цілі абзаци ЖБД, яких у витязі немає: між абзацами витягу і такі самі одразу
    після нього ("НГБС. ..." після "ГС. ..."). Решта ЖБД - не про цей витяг."""
    found = sorted((item for item in items if item.section is section), key=lambda item: item.place)
    if len(found) < 2:
        return []
    start, end = found[0].place[0], found[-1].place[1]
    free = [bound for bound in section.bounds if start < bound[0] and section.is_free(*bound)]
    extra = [bound for bound in free if bound[0] < end]
    if _NAMED_PARAGRAPH_RE.match(found[-1].text):
        for bound in (bound for bound in section.bounds if bound[0] >= end):
            if bound not in free or not _NAMED_PARAGRAPH_RE.match(section.piece(*bound)):
                break
            extra.append(bound)
    for bound in extra:   # щоб не назвати його ще раз для другого витягу цього дня
        section.take(*bound)
    return [Finding(EXTRA, point, jbd_text=section.piece(*bound)) for bound in extra]


def compare_day(extracts, jbd_path):
    """Звіряє пункти 4-6 витягів однієї дати з файлом ЖБД цієї дати."""
    result = DayResult(extracts[0].date, jbd_path, extracts)
    try:
        jbd = split_points(read_cell_paragraphs(jbd_path))
    except Exception as error:
        result.error = _short_error(error)
        return result

    by_place = {}
    for paragraph in jbd.paragraphs:
        if not paragraph.heading:
            by_place.setdefault(paragraph.place, []).append(paragraph)
    sections = {place: _Section(place, paragraphs) for place, paragraphs in by_place.items()}

    # Той самий абзац у двох витягах дня (ЩОДЕННА і ЗАВДАННЯ) шукається один раз.
    items, blocks = {}, []
    for extract in extracts:
        for point in POINTS:
            block = []
            for text in extract.points.get(point, []):
                item = items.setdefault((point, normalize(text)), _Item(point, text))
                if item not in block:
                    block.append(item)
            if block:
                blocks.append((extract, point, block, block[has_order_line([item.text for item in block]):]))
    order_lines = {id(block[0]) for _extract, _point, block, body in blocks if len(body) < len(block)}

    for point in POINTS:
        section = sections.get(str(point))
        if section is None:
            continue
        waiting = []
        for item in (item for (item_point, _norm), item in items.items() if item_point == point):
            place = section.find(item.norm)
            if place:
                item.settle(section, place)
            elif id(item) not in order_lines:
                waiting.append(item)
        _match_similar(section, waiting)

    absent = []
    for index, (_extract, point, block, body) in enumerate(blocks):
        section = sections.get(str(point))
        found = [item for item in body if item.section is not None]
        if found and len(body) < len(block) and block[0].section is None:
            _match_order_line(section, block[0], found)
        lost = [item for item in block if item.section is None]
        elsewhere = [other for place, other in sections.items() if place != str(point)]
        if not found:
            for item in body:
                _match_elsewhere(elsewhere, item)
            moved = [item for item in body if item.section is not None]
            if len(moved) * 2 < len(body):   # поодинокі збіги - ще не текст цього пункту
                absent.append(index)
        else:
            for item in lost:
                _match_elsewhere(elsewhere, item)

    for index, (extract, point, block, body) in enumerate(blocks):
        if index in absent:
            result.points.append(PointResult(extract, point, ABSENT, len(block)))
            continue
        findings, previous = [], None
        for item in block:
            if item.finding is None:
                item.finding = _finding(item)
                if item.finding is not None and item.finding.kind == MISSING and previous is not None:
                    item.finding.after = previous.text
            if item.finding is not None:
                findings.append(item.finding)
            previous = item
        section = sections.get(str(point))
        if section is not None:
            findings += _extra_paragraphs(section, point, body)
        result.points.append(PointResult(extract, point, DIFFERENT if findings else SAME, len(block), findings))
    return result


@dataclass
class Comparison:
    extracts_dir: str
    log_war_dir: str
    days: list                        # [DayResult] - дні, для яких є ЖБД
    without_log_war: list             # [(дата, [ExtractFile])] - ЖБД за ці дати немає


def compare(extracts, log_war_dir, progress=None, warn=print):
    """Звіряє всі витяги з ЖБД теки log_war_dir. progress(i, total) - для рядка
    "лоудингу" в консолі."""
    log_wars = scan_log_war_folder(log_war_dir, warn)
    by_date = {}
    for extract in extracts:
        by_date.setdefault(extract.date, []).append(extract)
    days, without = [], []
    dates = sorted(by_date)
    for index, date in enumerate(dates, 1):
        if date in log_wars:
            days.append(compare_day(by_date[date], log_wars[date]))
        else:
            without.append((date, by_date[date]))
        if progress:
            progress(index, len(dates))
    return Comparison(os.path.dirname(extracts[0].path) if extracts else "", log_war_dir, days, without)


def log_war_folders(resources_dir):
    """Теки resources (і їхні підтеки), де є файли ЖБД: [(шлях, [дати])]."""
    folders = []
    if not os.path.isdir(resources_dir):
        return folders
    for name in sorted(os.listdir(resources_dir)):
        path = os.path.join(resources_dir, name)
        if not os.path.isdir(path):
            continue
        dates = sorted(scan_log_war_folder(path, warn=lambda _message: None))
        if dates:
            folders.append((path, dates))
    return folders
