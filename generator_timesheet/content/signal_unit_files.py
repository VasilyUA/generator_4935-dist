"""Рапорти й відомості РОП-ВОП підрозділів за обрану дату з групи Signal
BCHS_SIGNAL_GROUP_NAME (тієї самої, де файли БЧС) - у
REPORT_UNIT_DIR/ДД.ММ.РРРР і SCHEDULE_UNIT_DIR/ДД.ММ.РРРР.

Що береться: вкладення, надіслані цього дня, крім файлів БЧС (їх завантажує
content/signal_bchs.py), цитат, прев'ю посилань, тексту, аудіо й відео.

Вид документа - за назвою файлу (unit_documents.kind_by_name), для фото - за
підписом повідомлення, інакше за вмістом (текст чи розпізнавання,
unit_documents.classify_document; Excel - відомість, якщо в ньому є
заголовок відомості). Решта (відпускні квитки тощо) не зберігається. Кілька
фото одного повідомлення - сторінки одного документа: вид визначається за
першим фото, а зберігаються вони одним PDF.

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
from content.ocr_engine import CACHE_DIR_NAME, IMAGE_EXTENSIONS, file_digest
from content.signal_bchs import (
    SignalFetchError,
    _contains_marker,
    _decrypt_to,
    _find_conversation_id,
    _open_db,
    _sent_on_date,
    _signal_source_dir,
)
from content.unit_documents import (
    OTHER_KIND,
    REPORT_KIND,
    SCHEDULE_KIND,
    classify_document,
    kind_by_name,
)
from utils.progress_line import Eta

_SENDER_DAYS = 31
_SENDER_SHARE = 0.8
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


@dataclass
class _Document:
    """Документ з одного чи кількох вкладень (фото одного повідомлення)."""
    rows: list
    sent_at: int
    name: str
    extension: str
    unit: str = None
    kind: str = None
    temp_paths: list = field(default_factory=list)


@dataclass
class UnitFilesResult:
    """saved - {вид: [(підрозділ чи None, назва файлу)]}; missing -
    [підрозділи з BCHS_EXPECTED_SUBDIVISIONS без рапорту за дату]; skipped - скільки інших вкладень (не рапорт і не
    відомість) не збережено; unclassified - [(назва, причина)] - вид не
    визначено (вміст не прочитати), не збережено; failed - назви вкладень,
    які не вдалося розшифрувати."""
    saved: dict = field(default_factory=dict)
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
    names = [texts[0]] if texts[0] else texts[1:]
    kind = next((kind for kind in map(kind_by_name, names) if kind), None)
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


def _excel_kind(path):
    from content.schedule_reader import read_schedule_marks
    try:
        _marks, people = read_schedule_marks(path)
    except Exception:  # не Excel-відомість (пошкоджений файл тощо)
        return OTHER_KIND
    return SCHEDULE_KIND if people else OTHER_KIND


def _classify(document, cache_dir):
    """(вид, причина) за вмістом першого вкладення (для фото - першого фото);
    вид None - вміст не прочитати (причина - чому)."""
    path = document.temp_paths[0]
    if document.extension in _EXCEL_EXTENSIONS:
        return _excel_kind(path), ""
    extension = os.path.splitext(path)[1].lower()
    if extension not in (".pdf", ".docx") + IMAGE_EXTENSIONS:
        return None, f"формат {extension or 'без розширення'} не прочитати"
    kind, content = classify_document(path, cache_dir=cache_dir)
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
    day_mark = target_date.strftime("%d.%m")
    groups, kept = defaultdict(list), []
    for document in documents:
        if document.unit is None:
            kept.append(document)
        else:
            groups[(document.kind, document.unit)].append(document)
    for group in groups.values():
        kept.append(max(group, key=lambda d: (day_mark in (d.rows[0].get("fileName") or ""), d.sent_at)))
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


def _prepare(document, index, temp_dir, cache_dir, source_dir, result, ready):
    """Розшифровує сторінки документа в temp_dir і визначає його вид, якщо
    за назвою не вдалося. Рапорт чи відомість - у ready; решта - у
    лічильники й списки result."""
    for number, row in enumerate(document.rows):
        path = os.path.join(temp_dir, f"{index}-{number}{_extension(row)}")
        if _decrypt_to(source_dir, row, path):
            document.temp_paths.append(path)
        else:
            result.failed.append(row.get("fileName") or document.name)
    if not document.temp_paths:
        return
    if document.kind is None:
        document.kind, reason = _classify(document, cache_dir)
        if document.kind is None:
            result.unclassified.append((document.name, reason))
            return
    if document.kind == OTHER_KIND:
        result.skipped += 1
        return
    ready.append(document)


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

    units_by_sender = sender_units(rows)
    today_rows = _unique_rows([row for row in rows if _sent_on_date(row["sentAt"], target_date) and _is_candidate(row)])
    documents = _documents(today_rows, units_by_sender)
    result = UnitFilesResult()
    temp_dir = tempfile.mkdtemp(prefix="unit_files_")
    move_cache = cache_dir is None
    if move_cache:
        cache_dir = os.path.join(temp_dir, CACHE_DIR_NAME)
    # Документ без виду за назвою розпізнається (секунди), решта лише
    # розшифровується (мить) - час чекання рахується для них окремо.
    eta = Eta({True: sum(document.kind is None for document in documents),
               False: sum(document.kind is not None for document in documents)})
    if progress:
        progress(0, len(documents), eta.remaining())
    try:
        ready = []
        for index, document in enumerate(documents):
            recognized, started = document.kind is None, time.monotonic()
            try:
                _prepare(document, index, temp_dir, cache_dir, source_dir, result, ready)
            finally:
                eta.done(recognized, time.monotonic() - started)
                if progress:
                    progress(index + 1, len(documents), eta.remaining())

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
    finally:
        shutil.rmtree(temp_dir, ignore_errors=True)

    reported = {unit for unit, _name in result.saved.get(REPORT_KIND, []) if unit}
    result.missing = [unit for unit in BCHS_EXPECTED_SUBDIVISIONS if unit not in reported]
    return result
