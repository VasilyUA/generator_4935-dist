"""Завантаження файлів БЧС з групи Signal ("Група Signal з БЧС" аркуша
"Загальні") за дні входу на позиції - для завдання людини в БР "вхід вихід"
(content/bchs_tasks.py). Кожен день - своя тека resources/information_unit/
дд.мм.рррр: перед завантаженням вона очищується, файли в корені
information_unit (поза Signal) не чіпаються.

Власна копія логіки generator_timesheet (content/signal_bchs.py) - проєкти не
імпортують один одного (рішення користувача). Як і там, вкладення читаються
прямо з таблиці message_attachments бази Signal Desktop (sigexport 3.6.0 шукає
їх у старій схемі й не знаходить), а ключ бази й розшифрування - з sigexport.
База Signal лише читається."""
import os
import re
import shutil
from datetime import datetime
from pathlib import Path

from content.bchs_tasks import SUPPORTED_EXTENSIONS, day_folder

BCHS_FILENAME_MARKER = "БЧС"


class SignalFetchError(Exception):
    """Очікувана помилка (Signal не встановлено, групу не знайдено ...) - її
    показують жовтим і працюють далі з тим, що вже є в теках."""


def _signal_source_dir():
    appdata = os.getenv("APPDATA")
    if not appdata:
        raise SignalFetchError("змінна середовища APPDATA не встановлена - Signal Desktop шукати нема де.")
    source_dir = os.path.join(appdata, "Signal")
    if not os.path.isfile(os.path.join(source_dir, "config.json")):
        raise SignalFetchError(f"не знайдено встановлений Signal Desktop у {source_dir}.")
    return source_dir


def _open_db(source_dir):
    try:
        from sigexport import crypto
        from sqlcipher3 import dbapi2
    except ImportError as error:
        raise SignalFetchError(f"не встановлено пакет для читання Signal ({error.name}).") from error
    try:
        key = crypto.get_key(Path(source_dir), None)
    except Exception as error:
        raise SignalFetchError(f"не вдалося розшифрувати ключ бази Signal Desktop: {error}") from error
    db = dbapi2.connect(os.path.join(source_dir, "sql", "db.sqlite"))
    cursor = db.cursor()
    cursor.execute(f"PRAGMA KEY = \"x'{key}'\"")
    cursor.execute("PRAGMA cipher_page_size = 4096")
    cursor.execute("PRAGMA kdf_iter = 64000")
    cursor.execute("PRAGMA cipher_hmac_algorithm = HMAC_SHA512")
    cursor.execute("PRAGMA cipher_kdf_algorithm = PBKDF2_HMAC_SHA512")
    return db, cursor


def _find_conversation_id(cursor, group_name):
    cursor.execute("SELECT id FROM conversations WHERE name = ? OR profileName = ?", (group_name, group_name))
    row = cursor.fetchone()
    return row[0] if row else None


def _sent_on(sent_at_ms, target_date):
    """sentAt (мс Unix-часу) - локальна дата надсилання; дату в назві файлу
    пишуть по-різному, а sentAt однозначний."""
    return sent_at_ms is not None and datetime.fromtimestamp(sent_at_ms / 1000).date() == target_date


def _candidate_rows(cursor, conversation_id, target_date):
    cursor.execute(
        """
        SELECT fileName, sentAt, path, localKey, size, version
        FROM message_attachments
        WHERE conversationId = ? AND error IS NULL AND path IS NOT NULL
        """,
        (conversation_id,),
    )
    rows = []
    for file_name, sent_at, path, local_key, size, version in cursor.fetchall():
        if os.path.splitext(file_name or "")[1].lower() not in SUPPORTED_EXTENSIONS:
            continue
        if BCHS_FILENAME_MARKER.upper() not in (file_name or "").upper():
            continue
        if not _sent_on(sent_at, target_date):
            continue
        rows.append({"fileName": file_name, "sentAt": sent_at, "path": path, "localKey": local_key,
                     "size": size, "version": version})
    return rows


_NAME_WORD_RE = re.compile(r"[0-9A-Za-zА-Яа-яІіЇїЄєҐґ']+")
_NON_ALNUM_RE = re.compile(r"[^0-9A-Za-zА-Яа-яІіЇїЄєҐґ]+")


def _name_words(file_name):
    words = _NAME_WORD_RE.findall(os.path.splitext(file_name)[0].upper())
    return words + [first + second for first, second in zip(words, words[1:])]


def _subdivision_key(name):
    return "".join(str(name).upper().split())


def file_subdivision(file_name, subdivisions):
    """Підрозділ (з subdivisions - таблиця "Підрозділи"), чий це файл БЧС, чи None."""
    words = _name_words(file_name)
    keys = [(subdivision, _subdivision_key(subdivision)) for subdivision in subdivisions]
    exact = [subdivision for subdivision, key in keys if key in words]
    if exact:
        return exact[0]
    for subdivision, key in keys:
        for word in words:
            shorter = min(word, key, key=len)
            if len(shorter) >= 3 and (word.startswith(key) or key.startswith(word)):
                return subdivision
    return None


def _dedupe_keep_latest(rows, target_date, subdivisions):
    """Один файл від підрозділу: з датою дня в назві, а з кількох таких -
    найсвіжіший (за день надходять і виправлення за вчора)."""
    day_mark = target_date.strftime("%d.%m")
    groups = {}
    for row in rows:
        key = file_subdivision(row["fileName"], subdivisions) or _NON_ALNUM_RE.sub("", row["fileName"]).upper()
        groups.setdefault(key, []).append(row)
    return [max(group, key=lambda row: (day_mark in row["fileName"], row["sentAt"])) for group in groups.values()]


def _save_attachment(source_dir, dest_dir, row):
    normalized_path = row["path"].replace("\\", "/").replace("/", os.sep)
    src_path = os.path.join(source_dir, "attachments.noindex", normalized_path)
    dst_path = os.path.join(dest_dir, row["fileName"])
    try:
        if int(row.get("version") or 0) >= 2:
            from sigexport.files import decrypt_attachment
            decrypt_attachment(row, Path(src_path), Path(dst_path))
        else:
            shutil.copy2(src_path, dst_path)
    except (ValueError, OSError):
        return False
    return True


def clear_day_folder(folder):
    """Тека дня - порожня (файли попереднього завантаження прибираються)."""
    if os.path.isdir(folder):
        shutil.rmtree(folder)
    os.makedirs(folder, exist_ok=True)


def fetch_bchs_for_days(days, information_unit_dir, group_name, subdivisions=()):
    """Завантажує БЧС, надіслані в Signal кожного дня з days (datetime), у теки
    днів. Повертає {день: [імена файлів]}; Signal недоступний - SignalFetchError
    (теки тоді не чіпаються)."""
    if not group_name:
        raise SignalFetchError("у книзі налаштувань не вказано «Група Signal з БЧС» (аркуш «Загальні»).")
    source_dir = _signal_source_dir()
    db, cursor = _open_db(source_dir)
    try:
        conversation_id = _find_conversation_id(cursor, group_name)
        if conversation_id is None:
            raise SignalFetchError(f"у Signal не знайдено групу «{group_name}».")
        planned = {
            day: _dedupe_keep_latest(_candidate_rows(cursor, conversation_id, day.date()), day.date(), subdivisions)
            for day in days
        }
    finally:
        db.close()
    saved = {}
    for day, rows in planned.items():
        folder = day_folder(information_unit_dir, day)
        clear_day_folder(folder)
        saved[day] = [row["fileName"] for row in rows if _save_attachment(source_dir, folder, row)]
    return saved
