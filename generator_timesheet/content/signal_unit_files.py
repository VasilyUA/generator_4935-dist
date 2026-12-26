"""Рапорти й відомості РОП-ВОП підрозділів за обрану дату з групи Signal
BCHS_SIGNAL_GROUP_NAME (тієї самої, де файли БЧС) - у
REPORT_UNIT_DIR/ДД.ММ.РРРР і SCHEDULE_UNIT_DIR/ДД.ММ.РРРР.

Що береться: вкладення за цей день, крім файлів БЧС (їх завантажує
content/signal_bchs.py), цитат, прев'ю посилань, тексту, аудіо й відео.

За який день документ (_day_of) - зазвичай за день, коли його надіслано. Але
рапорт буває й запізнілий (реальний випадок: рапорт за 24.12 надіслано
25.12, а програма писала "Немає рапорту"). Тож:
- у назві дата, на 1-_LATE_DAYS дні раніша за день надсилання, - документ за
  ту дату (якщо в шапці рапорту не стоїть день надсилання: тоді дату в назві
  не виправили); дата поза цими днями (давня, майбутня) нічого не каже;
- у назві рапорту дати немає - за датою в його шапці ("станом на 16 годину
  00 хвилин 24 грудня 2026 року"), якщо іншого рапорту за той день підрозділ
  не надсилав: інакше це рапорт за день надсилання, де не виправили шапку.
  Рапорти без дати в назві, надіслані після обраної дати, читаються лише від
  підрозділів, рапорту яких за неї немає.

Вид документа - за назвою файлу (unit_documents.kind_by_name), для фото - за
підписом повідомлення, інакше за вмістом (текст чи розпізнавання,
unit_documents.classify_document; Excel - відомість, якщо в ньому є
заголовок відомості). Решта (відпускні квитки тощо) не зберігається. Кілька
фото одного повідомлення - сторінки одного документа: вид визначається за
першим фото, а зберігаються вони одним PDF.

"Рапортом" називають і особистий рапорт військовослужбовця ("рапорт на
відпустку" - підписи фото 23 і 24.12.2026), а від підрозділу береться один
рапорт - найсвіжіший, тож особистий міг би стати на місце щоденного. Тому
без слова "щоденний" (_DAILY_NAME_RE) фото - завжди за вмістом, а файл - ні,
якщо в ньому особистий рапорт (unit_documents.is_personal_report).

Підрозділ - з назви файлу чи підпису, інакше за відправником: кожен командир
надсилає файли свого підрозділу з одного акаунта, тож підрозділ відправника -
той, до якого належить не менше _SENDER_SHARE його файлів з назвою підрозділу
за останні _SENDER_DAYS днів. Такий підрозділ дописується на початок назви
збереженого файлу ("<підрозділ> - <назва>"), і далі файл читається за назвою.

Від підрозділу береться один документ кожного виду - найсвіжіший, з
перевагою назві з датою дня (як і файли БЧС). Документи невідомого
підрозділу зберігаються всі.

"Немає рапорту" - кожен підрозділ з BCHS_EXPECTED_SUBDIVISIONS без рапорту
за дату: рапорт подають усі. Відомостей РОП-ВОП не чекаємо: немає відомості -
отже, ніхто з підрозділу не на РОП/ВОП/ТОТ/ТМП (пояснення користувача
15.12.2026).

Розшифровані копії для визначення виду лежать у тимчасовій теці, яка
видаляється одразу після завантаження."""

import os
import re
import shutil
import tempfile
import time
from collections import Counter, defaultdict
from dataclasses import dataclass, field
from datetime import datetime, timedelta

from constants import BCHS_EXPECTED_SUBDIVISIONS, BCHS_FILENAME_MARKER, BCHS_SIGNAL_GROUP_NAME
from content.bchs_subdivisions import file_subdivision
from content.daily_report_reader import _UKRAINIAN_MONTHS_GENITIVE
from content.ocr_engine import CACHE_DIR_NAME, IMAGE_EXTENSIONS, file_digest, fold
from content.signal_bchs import (
    SignalFetchError,
    _contains_marker,
    _decrypt_to,
    _find_conversation_id,
    _open_db,
    _signal_source_dir,
)
from content.unit_documents import (
    OTHER_KIND,
    REPORT_KIND,
    SCHEDULE_KIND,
    classify_document,
    is_personal_report,
    kind_by_name,
    ratio,
    read_document,
)
from utils.progress_line import Eta

_SENDER_DAYS = 31
_SENDER_SHARE = 0.8
# На скільки днів пізніше за свій день документ ще шукаємо (за місяць у групі
# запізнілі - 4 рапорти, усі на день).
_LATE_DAYS = 3
# Назва щоденного рапорту: "Щоденний рапорт ...", "Щод_рап ...", "Рапорт на
# поточну добу ...".
_DAILY_NAME_RE = re.compile(r"щод|добу", re.IGNORECASE)
# "24.12.26", "24.12.2026", "24_12_2026", "24.12" у назві файлу: день і місяць
# (рік не зіставляється: траплявся рапорт "21.12.2027" за 21.12.2026).
_NAME_DATE_RE = re.compile(r"(?<!\d)(\d{1,2})[._-](\d{1,2})(?!\d)")
# "24 грудня 2026 року" в шапці рапорту - перших _HEADER_LENGTH знаках, після
# fold; місяць - нечітко (OCR читає і "грулня").
_HEADER_LENGTH = 400
_HEADER_DATE_RE = re.compile(r"(?<!\d)(\d{1,2})\W{0,3}([а-я]{4,10})\W{0,3}20\d{2}")
_MONTHS = {number: fold(name) for name, number in _UKRAINIAN_MONTHS_GENITIVE.items()}
_MONTH_RATIO = 0.7
_EXCEL_EXTENSIONS = (".xlsx", ".xlsm", ".xls")
_DOCUMENT_EXTENSIONS = (".pdf", ".docx", ".doc") + _EXCEL_EXTENSIONS + IMAGE_EXTENSIONS + (".heic",)
_EXTENSION_BY_TYPE = {
    "image/jpeg": ".jpg", "image/png": ".png", "image/webp": ".webp", "image/heic": ".heic", "image/bmp": ".bmp",
    "image/tiff": ".tif", "application/pdf": ".pdf",
    "application/vnd.openxmlformats-officedocument.wordprocessingml.document": ".docx",
    "application/msword": ".doc",
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet": ".xlsx",
    "application/vnd.ms-excel.sheet.macroEnabled.12": ".xlsm", "application/vnd.ms-excel": ".xls",
}
_BAD_NAME_CHARS_RE = re.compile(r'[<>:"/\\|?*\x00-\x1f]')
# Сторінка PDF з фото - ширина аркуша A4 (дюйми): так 300 dpi розпізнавання
# дає звичний розмір, хоч би яке велике було фото.
_A4_WIDTH_INCHES = 8.27

KIND_TITLES = {REPORT_KIND: "рапорт", SCHEDULE_KIND: "відомість"}


def _days_up_to(day):
    """day і _LATE_DAYS днів перед ним - від найближчого."""
    return [day - timedelta(days=offset) for offset in range(_LATE_DAYS + 1)]


@dataclass
class _Document:
    """Документ з одного чи кількох вкладень (фото одного повідомлення).
    text - текст першого вкладення, якщо його вже прочитано."""
    rows: list
    sent_at: int
    name: str
    extension: str
    unit: str = None
    kind: str = None
    text: str = None
    temp_paths: list = field(default_factory=list)

    @property
    def sent_day(self):
        return _local_day(self.sent_at)

    @property
    def named_day(self):
        """День із назви файлу (для фото - з підпису): день надсилання чи до
        _LATE_DAYS днів раніше. None - дати в назві немає чи вона інша."""
        pairs = {(int(day), int(month)) for name in _row_names(self.rows[0])
                 for day, month in _NAME_DATE_RE.findall(name)}
        return next((day for day in _days_up_to(self.sent_day) if (day.day, day.month) in pairs), None)

    @property
    def is_named_daily(self):
        return _is_named_daily(self.rows[0])


@dataclass
class UnitFilesResult:
    """saved - {вид: [(підрозділ чи None, назва файлу)]}; late - {вид:
    [(підрозділ чи None, назва файлу, день надсилання)]} - ті зі збережених,
    які надіслано пізніше за дату; missing - [підрозділи з BCHS_EXPECTED_SUBDIVISIONS без
    рапорту за дату]; skipped - скільки інших вкладень (не рапорт і не
    відомість) не збережено; unclassified - [(назва, причина)] - вид не
    визначено (вміст не прочитати), не збережено; failed - назви вкладень,
    які не вдалося розшифрувати."""
    saved: dict = field(default_factory=dict)
    late: dict = field(default_factory=dict)
    missing: list = field(default_factory=list)
    skipped: int = 0
    unclassified: list = field(default_factory=list)
    failed: list = field(default_factory=list)


def _attachment_rows(cursor, conversation_id, since_ms):
    cursor.execute(
        """
        SELECT a.messageId, a.orderInMessage, a.editHistoryIndex, a.sentAt, a.fileName, a.contentType,
               a.path, a.localKey, a.size, a.version, a.caption, m.sourceServiceId, m.body
        FROM message_attachments a
        LEFT JOIN messages m ON m.id = a.messageId
        WHERE a.conversationId = ?
          AND a.attachmentType = 'attachment'
          AND a.error IS NULL
          AND a.path IS NOT NULL
          AND a.sentAt >= ?
        """,
        (conversation_id, since_ms),
    )
    keys = ("messageId", "orderInMessage", "editHistoryIndex", "sentAt", "fileName", "contentType", "path",
            "localKey", "size", "version", "caption", "sender", "body")
    return [dict(zip(keys, row)) for row in cursor.fetchall()]


def _local_day(sent_at_ms):
    return datetime.fromtimestamp(sent_at_ms / 1000).date()


def _row_names(row):
    """Назва файлу, а для вкладення без назви (фото) - підпис і текст повідомлення."""
    return [row["fileName"]] if row.get("fileName") else [row.get("caption") or "", row.get("body") or ""]


def _is_named_daily(row):
    return any(map(_DAILY_NAME_RE.search, _row_names(row)))


def _extension(row):
    extension = os.path.splitext(row.get("fileName") or "")[1].lower()
    return extension or _EXTENSION_BY_TYPE.get((row.get("contentType") or "").lower(), "")


def _is_photo(row):
    return not row.get("fileName") and (row.get("contentType") or "").lower().startswith("image/")


def _is_candidate(row):
    content_type = (row.get("contentType") or "").lower()
    if content_type.startswith(("audio/", "video/")) or content_type == "text/x-signal-plain":
        return False
    extension = _extension(row)
    if extension not in _DOCUMENT_EXTENSIONS:
        return False
    return not (extension in _EXCEL_EXTENSIONS and _contains_marker(row.get("fileName"), BCHS_FILENAME_MARKER))


def sender_units(rows):
    """{відправник: підрозділ} - за назвами його файлів (не менше _SENDER_SHARE
    файлів з назвою підрозділу - одного підрозділу)."""
    counts = defaultdict(Counter)
    for row in rows:
        unit = file_subdivision(row.get("fileName") or "")
        if unit and row.get("sender"):
            counts[row["sender"]][unit] += 1
    result = {}
    for sender, units in counts.items():
        unit, count = units.most_common(1)[0]
        if count >= _SENDER_SHARE * sum(units.values()):
            result[sender] = unit
    return result


def _row_kind_and_unit(row, units_by_sender):
    """(вид за назвою/підписом чи None, підрозділ за назвою/підписом/відправником чи None)."""
    texts = [row.get("fileName") or "", row.get("caption") or "", row.get("body") or ""]
    kind = next((kind for kind in map(kind_by_name, _row_names(row)) if kind), None)
    if kind == REPORT_KIND and _is_photo(row) and not _is_named_daily(row):
        kind = None  # напр. "рапорт на відпустку" - вирішує вміст
    unit = next((unit for unit in map(file_subdivision, texts) if unit), None)
    return kind, unit or units_by_sender.get(row.get("sender"))


def _unique_rows(rows):
    """Одне вкладення - один рядок: відредаговане повідомлення дає кілька
    рядків з тим самим файлом (editHistoryIndex)."""
    by_place = {}
    for row in rows:
        key = (row["messageId"], row["orderInMessage"])
        current = by_place.get(key)
        if current is None or (row.get("editHistoryIndex") or 0) < (current.get("editHistoryIndex") or 0):
            by_place[key] = row
    seen, result = set(), []
    for row in sorted(by_place.values(), key=lambda r: (r["sentAt"] or 0, r["messageId"], r["orderInMessage"] or 0)):
        if row["path"] in seen:
            continue
        seen.add(row["path"])
        result.append(row)
    return result


def _documents(rows, units_by_sender):
    """_Document на кожен файл і по одному на фото кожного повідомлення."""
    photos = defaultdict(list)
    documents = []
    for row in rows:
        if _is_photo(row):
            photos[row["messageId"]].append(row)
            continue
        documents.append(_Document([row], row["sentAt"] or 0, row["fileName"], _extension(row)))
    for message_rows in photos.values():
        message_rows.sort(key=lambda r: r["orderInMessage"] or 0)
        first = message_rows[0]
        when = datetime.fromtimestamp((first["sentAt"] or 0) / 1000)
        extension = _extension(first) if len(message_rows) == 1 else ".pdf"
        documents.append(_Document(message_rows, first["sentAt"] or 0, f"фото {when:%H-%M}", extension))
    for document in documents:
        document.kind, document.unit = _row_kind_and_unit(document.rows[0], units_by_sender)
    return documents


def _documents_around(rows, target_date, units_by_sender):
    """Документи, надіслані в target_date і за _LATE_DAYS днів до й після
    неї. Той самий файл, надісланий у різні дні, - кожного дня свій."""
    by_day = defaultdict(list)
    for row in rows:
        if row["sentAt"] is not None and _is_candidate(row):
            by_day[_local_day(row["sentAt"])].append(row)
    days = [target_date + timedelta(days=offset) for offset in range(-_LATE_DAYS, _LATE_DAYS + 1)]
    return [document for day in days for document in _documents(_unique_rows(by_day[day]), units_by_sender)]


def _text(document, cache_dir):
    """Текст першого вкладення документа - читається один раз."""
    if document.text is None:
        document.text = read_document(document.temp_paths[0], cache_dir=cache_dir).text
    return document.text


def _day_in_header(document, cache_dir):
    """День із шапки рапорту ("... 24 грудня 2026 року"): день надсилання чи
    до _LATE_DAYS днів раніше. None - дати не прочитано чи вона інша (напр.
    "20 грудня" в рапорті, надісланому 19.12, - помилка підрозділу)."""
    match = _HEADER_DATE_RE.search(fold(" ".join(_text(document, cache_dir).split())[:_HEADER_LENGTH]))
    if not match:
        return None
    return next((day for day in _days_up_to(document.sent_day)
                 if day.day == int(match[1]) and ratio(match[2], _MONTHS[day.month]) >= _MONTH_RATIO), None)


def _day_of(document, documents, cache_dir):
    """За який день документ - див. опис модуля. documents - усі документи
    цих днів (чи є від підрозділу інший рапорт за день із шапки)."""
    sent, named = document.sent_day, document.named_day
    if document.kind != REPORT_KIND or named == sent:
        return named or sent
    written = _day_in_header(document, cache_dir)
    if written == sent:
        return sent
    if named or written is None:
        return named or sent
    has_own = any(other is not document and other.unit == document.unit and other.kind in (REPORT_KIND, None)
                  and (other.named_day or other.sent_day) == written for other in documents)
    return sent if has_own else written


def _excel_kind(path):
    from content.schedule_reader import read_schedule_marks
    try:
        _marks, people = read_schedule_marks(path)
    except Exception:  # не Excel-відомість (пошкоджений файл тощо)
        return OTHER_KIND
    return SCHEDULE_KIND if people else OTHER_KIND


def _classify(document, cache_dir):
    """(вид, причина) за вмістом першого вкладення (для фото - першого фото);
    вид None - вміст не прочитати (причина - чому). Прочитаний текст - у
    document.text."""
    path = document.temp_paths[0]
    if document.extension in _EXCEL_EXTENSIONS:
        return _excel_kind(path), ""
    extension = os.path.splitext(path)[1].lower()
    if extension not in (".pdf", ".docx") + IMAGE_EXTENSIONS:
        return None, f"формат {extension or 'без розширення'} не прочитати"
    kind, content = classify_document(path, cache_dir=cache_dir)
    document.text = content.text
    if not content.method:
        return None, content.reason
    return kind, ""


def _photos_to_pdf(paths, target):
    from PIL import Image, ImageOps
    pages = []
    for path in paths:
        with Image.open(path) as image:
            pages.append(ImageOps.exif_transpose(image).convert("RGB"))
    first, rest = pages[0], pages[1:]
    first.save(target, "PDF", save_all=True, append_images=rest, resolution=first.width / _A4_WIDTH_INCHES)


def _safe_name(name):
    cleaned = _BAD_NAME_CHARS_RE.sub("_", name).strip(" .")
    return cleaned or "файл"


def _target_name(document):
    """Назва збереженого файлу; підрозділ, якого немає в назві (знайдений за
    підписом чи відправником), - на початку: далі файл читається за назвою."""
    file_name = document.rows[0].get("fileName")
    stem = os.path.splitext(file_name)[0] if file_name else document.name
    if document.unit and not (file_name and file_subdivision(file_name)):
        stem = f"{document.unit} - {stem}"
    return _safe_name(stem) + document.extension


def _keep_latest(documents, target_date):
    """Один документ кожного виду від підрозділу: з датою дня в назві, а з
    кількох - найсвіжіший. Документи невідомого підрозділу - усі."""
    groups, kept = defaultdict(list), []
    for document in documents:
        if document.unit is None:
            kept.append(document)
        else:
            groups[(document.kind, document.unit)].append(document)
    for group in groups.values():
        kept.append(max(group, key=lambda d: (d.named_day == target_date, d.sent_at)))
    return sorted(kept, key=lambda d: d.sent_at)


def _move_cache(cache_dir, digest, target_dir):
    """Кеш розпізнавання файлу (за вмістом) - у теку кешу target_dir, щоб
    звірка не розпізнавала вдруге."""
    if not os.path.isdir(cache_dir):
        return
    target_cache = os.path.join(target_dir, CACHE_DIR_NAME)
    for name in os.listdir(cache_dir):
        if name.startswith(digest[:40]):
            os.makedirs(target_cache, exist_ok=True)
            shutil.move(os.path.join(cache_dir, name), os.path.join(target_cache, name))


def _reset_folder(folder):
    """Тека дати - заново (лише вона: інші дати не чіпаються)."""
    if os.path.isdir(folder):
        shutil.rmtree(folder)
    os.makedirs(folder)


def _prepare(document, index, temp_dir, cache_dir, source_dir, result):
    """Розшифровує сторінки документа в temp_dir і визначає його вид, якщо
    за назвою не вдалося. Повертає, чи це рапорт або відомість; решта - у
    лічильники й списки result."""
    for number, row in enumerate(document.rows):
        path = os.path.join(temp_dir, f"{index}-{number}{_extension(row)}")
        if _decrypt_to(source_dir, row, path):
            document.temp_paths.append(path)
        else:
            result.failed.append(row.get("fileName") or document.name)
    if not document.temp_paths:
        return False
    if document.kind is None:
        document.kind, reason = _classify(document, cache_dir)
        if document.kind is None:
            result.unclassified.append((document.name, reason))
            return False
    elif (document.kind == REPORT_KIND and not document.is_named_daily
          and is_personal_report(_text(document, cache_dir))):
        document.kind = OTHER_KIND
    if document.kind == OTHER_KIND:
        result.skipped += 1
        return False
    return True


def _is_read(document):
    """Чи документ доведеться читати (скан - секунди розпізнавання): вид не
    видно з назви, рапорт без дати дня надсилання в назві (_day_of) чи без
    слова "щоденний" (_prepare)."""
    return document.kind is None or (document.kind == REPORT_KIND and (
        document.named_day != document.sent_day or not document.is_named_daily))


class _Steps:
    """Перебирає документи й після кожного повідомляє progress(зроблено,
    усього, скільки ще секунд чи None); номер документа - наскрізний, хоч би
    скільки разів викликано over(). Документи, які читаються, і ті, що лише
    розшифровуються (мить), - окремі середні часи."""

    def __init__(self, progress):
        self.progress = progress or (lambda *_state: None)
        self.done = 0

    def over(self, documents):
        total = self.done + len(documents)
        reads = [_is_read(document) for document in documents]
        eta = Eta({True: sum(reads), False: len(reads) - sum(reads)})
        self.progress(self.done, total, eta.remaining())
        for document, is_read in zip(documents, reads):
            started = time.monotonic()
            try:
                yield self.done, document
            finally:
                eta.done(is_read, time.monotonic() - started)
                self.done += 1
                self.progress(self.done, total, eta.remaining())


def _units_without_report(documents):
    reported = {document.unit for document in documents if document.kind == REPORT_KIND}
    return [unit for unit in BCHS_EXPECTED_SUBDIVISIONS if unit not in reported]


def _documents_of_day(documents, target_date, prepare, cache_dir, result, steps):
    """Рапорти й відомості за target_date серед documents (усі за ці дні).

    Спершу - надіслані в target_date і пізніші з цією датою в назві. Далі -
    лише для підрозділів, від яких рапорту так і немає: пізніші без дати в
    назві, за датою в шапці; вкладення тих днів, які не рапорти, у result не
    рахуються."""
    ready = []
    for index, document in steps.over([document for document in documents if document.sent_day == target_date
                                       or document.sent_day > target_date and document.named_day == target_date]):
        if prepare(document, index, result) and _day_of(document, documents, cache_dir) == target_date:
            ready.append(document)
    waiting = set(_units_without_report(ready))
    later = [document for document in documents if document.sent_day > target_date and document.named_day is None
             and document.kind in (REPORT_KIND, None) and document.unit in waiting]
    if later:
        for index, document in steps.over(later):
            if (prepare(document, index, UnitFilesResult()) and document.kind == REPORT_KIND
                    and _day_in_header(document, cache_dir) == target_date):
                ready.append(document)
    return ready


def fetch_unit_documents(target_date, report_root, schedule_root, group_name=BCHS_SIGNAL_GROUP_NAME,
                         progress=None, cache_dir=None):
    """Завантажує рапорти й відомості підрозділів за target_date у
    report_root/ДД.ММ.РРРР і schedule_root/ДД.ММ.РРРР. progress(зроблено,
    усього, скільки ще секунд чи None) - після кожного документа (для
    utils/progress_line.ProgressLine). cache_dir - постійний кеш
    розпізнавання (constants.OCR_CACHE_DIR): повторне завантаження того самого
    дня не розпізнає ті самі фото вдруге; None - тимчасовий кеш, з якого
    розпізнане переноситься в теки дат. Повертає UnitFilesResult;
    SignalFetchError - Signal недоступний чи групи немає."""
    source_dir = _signal_source_dir()
    since = datetime.combine(target_date - timedelta(days=_SENDER_DAYS), datetime.min.time())
    db, cursor = _open_db(source_dir)
    try:
        conversation_id = _find_conversation_id(cursor, group_name)
        if conversation_id is None:
            raise SignalFetchError(f"У Signal не знайдено чат/групу \"{group_name}\".")
        rows = _attachment_rows(cursor, conversation_id, int(since.timestamp() * 1000))
    finally:
        db.close()

    documents = _documents_around(rows, target_date, sender_units(rows))
    result = UnitFilesResult()
    temp_dir = tempfile.mkdtemp(prefix="unit_files_")
    move_cache = cache_dir is None
    if move_cache:
        cache_dir = os.path.join(temp_dir, CACHE_DIR_NAME)
    try:
        ready = _documents_of_day(
            documents, target_date,
            lambda document, index, into: _prepare(document, index, temp_dir, cache_dir, source_dir, into),
            cache_dir, result, _Steps(progress))
        roots = {REPORT_KIND: report_root, SCHEDULE_KIND: schedule_root}
        kept = _keep_latest(ready, target_date)
        folders = {kind: os.path.join(roots[kind], target_date.strftime("%d.%m.%Y"))
                   for kind in {document.kind for document in kept}}
        for folder in folders.values():
            _reset_folder(folder)
        used = set()
        for document in kept:
            folder = folders[document.kind]
            name = _target_name(document)
            stem, extension = os.path.splitext(name)
            number = 2
            while (folder, name.lower()) in used:
                name = f"{stem} ({number}){extension}"
                number += 1
            used.add((folder, name.lower()))
            target = os.path.join(folder, name)
            if len(document.temp_paths) > 1:
                _photos_to_pdf(document.temp_paths, target)
            else:
                shutil.copyfile(document.temp_paths[0], target)
            if move_cache and len(document.temp_paths) == 1:  # та сама копія - кеш розпізнавання придасться
                _move_cache(cache_dir, file_digest(target), folder)
            result.saved.setdefault(document.kind, []).append((document.unit, name))
            if document.sent_day != target_date:
                result.late.setdefault(document.kind, []).append((document.unit, name, document.sent_day))
    finally:
        shutil.rmtree(temp_dir, ignore_errors=True)

    result.missing = _units_without_report(kept)
    return result
