import sqlite3
from datetime import date, datetime

import pytest

from content import bchs_subdivisions
import content.signal_bchs as signal_bchs
from content.signal_bchs import SignalFetchError, _candidate_rows, _contains_marker, _dedupe_key, _dedupe_keep_latest, _has_supported_extension, _save_attachment, _sent_on_date, fetch_bchs_files


def _epoch_ms(dt):
    return int(dt.timestamp() * 1000)


# --- _contains_marker --------------------------------------------------

@pytest.mark.parametrize("file_name, expected", [
    ("БЧС Підрозділ1 01.10.2026.xlsx", True),
    ("бчс_Підрозділ2 01.10.26.xlsx", True),  # нижній регістр - теж збіг
    ("БЕТА 01.10.26. новий xlsx.xlsx", False),  # реальний випадок: немає "БЧС" узагалі
    (None, False),
])
def test_contains_marker(file_name, expected):
    assert _contains_marker(file_name, "БЧС") is expected


# --- _has_supported_extension ---------------------------------------------

@pytest.mark.parametrize("file_name, expected", [
    ("БЧС Підрозділ1 01.10.2026.xlsx", True),
    ("БЧС Підрозділ1 01.10.2026.xlsm", True),
    ("БЧС Підрозділ1 01.10.2026.xls", True),
    ("БЧС Підрозділ1 01.10.2026.docx", False),
    (None, False),
])
def test_has_supported_extension_matches_information_unit_reader(file_name, expected):
    """Ті самі розширення, що й information_unit_reader._SUPPORTED_EXTENSIONS
    (.xlsx/.xlsm/.xls) - не окремий список, який довелось би синхронізувати."""
    assert _has_supported_extension(file_name) is expected


# --- _sent_on_date -------------------------------------------------------

def test_sent_on_date_matches_the_local_calendar_day():
    sent_at = _epoch_ms(datetime(2026, 10, 1, 23, 59))

    assert _sent_on_date(sent_at, date(2026, 10, 1)) is True
    assert _sent_on_date(sent_at, date(2026, 10, 2)) is False


def test_sent_on_date_handles_a_missing_timestamp():
    assert _sent_on_date(None, date(2026, 10, 1)) is False


# --- _dedupe_keep_latest --------------------------------------------------

_OCT_1 = date(2026, 10, 1)


def test_dedupe_keep_latest_keeps_the_later_duplicate_by_exact_name():
    """Реальний випадок: повідомлення, відредаговане в Signal, лишає кілька
    рядків message_attachments з ТОЧНО тією самою назвою файлу - береться та
    з найбільшим sentAt, незалежно від порядку у вхідному списку."""
    older = {"fileName": "БЧС Підрозділ1 01.10.2026.xlsx", "sentAt": 100}
    newer = {"fileName": "БЧС Підрозділ1 01.10.2026.xlsx", "sentAt": 200}

    assert _dedupe_keep_latest([older, newer], _OCT_1) == [newer]
    assert _dedupe_keep_latest([newer, older], _OCT_1) == [newer]


def test_dedupe_keep_latest_keeps_distinct_names_separately():
    """Різні підрозділи - різні назви файлів за ТУ САМУ дату - не дублікати
    одне одного, лишаються ВСІ."""
    one = {"fileName": "БЧС Підрозділ1 01.10.2026.xlsx", "sentAt": 100}
    two = {"fileName": "БЧС Підрозділ2 01.10.2026.xlsx", "sentAt": 100}

    kept = _dedupe_keep_latest([one, two], _OCT_1)

    assert {row["fileName"] for row in kept} == {one["fileName"], two["fileName"]}


def test_dedupe_keep_latest_with_no_rows():
    assert _dedupe_keep_latest([], _OCT_1) == []


def test_dedupe_keep_latest_treats_punctuation_variants_of_the_same_name_as_duplicates():
    """Реальний випадок, підтверджений користувачем: "БЧС  Підрозділ_3
    16.10.2026.xlsx" (подвійний пробіл) і "БЧС Підрозділ_3_16.10.2026.xlsx"
    (підкреслення замість пробілу перед датою) - ТОЙ САМИЙ підрозділ і
    дата, лише інакше розставлена пунктуація (люди пишуть назву вручну) -
    раніше, за ТОЧНИМ (verbatim) збігом назви, НЕ вважались дублікатами, і
    завантажувались ОБИДВА файли. Тепер - дублікати, лишається лише
    актуальніший (більший sentAt), незалежно від порядку у вхідному списку."""
    older = {"fileName": "БЧС  Підрозділ_3 16.10.2026.xlsx", "sentAt": 100}
    newer = {"fileName": "БЧС Підрозділ_3_16.10.2026.xlsx", "sentAt": 200}
    day = date(2026, 10, 16)

    assert _dedupe_keep_latest([older, newer], day) == [newer]
    assert _dedupe_keep_latest([newer, older], day) == [newer]


@pytest.fixture
def known_subdivisions(monkeypatch):
    monkeypatch.setattr(signal_bchs, "file_subdivision",
                        lambda name: bchs_subdivisions.file_subdivision(name, ("1 абв", "вгдежз")))


def test_dedupe_keep_latest_keeps_one_file_per_subdivision(known_subdivisions, capsys):
    """Рішення користувача, реальний випадок: від підрозділу за день один файл,
    хоч би скільки він надіслав. Виправлений файл має іншу назву, тож за
    назвою дублікатом не вважався: завантажилось 14 файлів на 13 підрозділів.
    Яких файлів не взято, термінал не пише (теж рішення користувача)."""
    first = {"fileName": "БЧС ВГД.Е. 31.10.2026.xlsx", "sentAt": 100}
    corrected = {"fileName": "БЧС ВГД.Е. 31.10.2026 Виправленний.xlsx", "sentAt": 200}
    other = {"fileName": "БЧС 1 АБВ 31.10.xlsx", "sentAt": 150}

    assert _dedupe_keep_latest([first, other, corrected], date(2026, 10, 31)) == [corrected, other]
    assert capsys.readouterr().out == ""


def test_dedupe_keep_latest_prefers_the_chosen_date_over_the_newest_file(known_subdivisions):
    """Реальні випадки: за день надходять і виправлення за вчора. Найсвіжіший
    файл "30.09 ВИПРАВЛЕННИЙ" не має витіснити файл за 01.10, а за 02.10 з
    трьох лишається виправлений саме за 02.10, хоч би в якому порядку їх
    надіслали."""
    today = {"fileName": "БЧС ВГДЕЖЗ 01.10.2026.xlsx", "sentAt": 100}
    yesterday_corrected = {"fileName": "БЧС ВГДЕЖЗ 30.09.26 ВИПРАВЛЕННИЙ.xlsx", "sentAt": 200}
    assert _dedupe_keep_latest([today, yesterday_corrected], _OCT_1) == [today]

    second = {"fileName": "БЧС ВГДЕЖЗ 02.10.2026.xlsx", "sentAt": 100}
    second_corrected = {"fileName": "БЧС ВГДЕЖЗ 02.10.2026 ВИПРАВЛЕНИЙ.xlsx", "sentAt": 200}
    first_corrected = {"fileName": "БЧС ВГДЕЖЗ 01.10.2026 ВИПРАВЛЕНИЙ.xlsx", "sentAt": 300}
    assert _dedupe_keep_latest([second, second_corrected, first_corrected], date(2026, 10, 2)) == [second_corrected]


def test_dedupe_keep_latest_takes_the_newest_when_no_file_has_the_chosen_date(known_subdivisions):
    older = {"fileName": "БЧС 1 АБВ 28.10.xlsx", "sentAt": 100}
    newer = {"fileName": "БЧС 1 АБВ 29.10.xlsx", "sentAt": 200}

    assert _dedupe_keep_latest([newer, older], date(2026, 10, 30)) == [newer]


def test_dedupe_keep_latest_never_drops_a_file_of_an_unrecognized_subdivision(known_subdivisions):
    """Підрозділ не розпізнано - файл не можна вважати дублікатом чужого."""
    known = {"fileName": "БЧС 1 АБВ 01.10.xlsx", "sentAt": 100}
    unknown_one = {"fileName": "БЧС Щось 01.10.2026.xlsx", "sentAt": 200}
    unknown_two = {"fileName": "БЧС Інше 01.10.2026.xlsx", "sentAt": 300}

    assert _dedupe_keep_latest([known, unknown_one, unknown_two], _OCT_1) == [known, unknown_one, unknown_two]


def test_dedupe_keep_latest_stays_silent_about_the_same_file_edited_in_signal(known_subdivisions, capsys):
    older = {"fileName": "БЧС 1 АБВ 01.10.xlsx", "sentAt": 100}
    newer = {"fileName": "БЧС 1 АБВ 01.10.xlsx", "sentAt": 200}
    resent = {"fileName": "БЧС  1 АБВ_01.10.xlsx", "sentAt": 300}  # інші пробіли - той самий файл

    assert _dedupe_keep_latest([older, newer], _OCT_1) == [newer]
    assert _dedupe_keep_latest([older, newer, resent], _OCT_1) == [resent]
    assert capsys.readouterr().out == ""


# --- _dedupe_key -----------------------------------------------------------

@pytest.mark.parametrize("file_name, expected", [
    ("БЧС  Підрозділ_3 16.10.2026.xlsx", "БЧСПІДРОЗДІЛ316102026XLSX"),
    ("БЧС Підрозділ_3_16.10.2026.xlsx", "БЧСПІДРОЗДІЛ316102026XLSX"),
    ("бчс.Підрозділ5 07.10.2026.xlsx", "БЧСПІДРОЗДІЛ507102026XLSX"),  # нижній регістр і крапка - теж прибираються
    (None, ""),
])
def test_dedupe_key_normalizes_separators_and_case(file_name, expected):
    assert _dedupe_key(file_name) == expected


def test_dedupe_key_still_distinguishes_different_subdivisions():
    assert _dedupe_key("БЧС Підрозділ1 01.10.2026.xlsx") != _dedupe_key("БЧС Підрозділ2 01.10.2026.xlsx")


# --- _candidate_rows (справжній SQL, звичайний sqlite3 - та сама підмножина колонок) ---

def _make_db(rows, conversation_id="cid"):
    """rows - [(fileName, sentAt, path, localKey, size, version, error), ...]."""
    conn = sqlite3.connect(":memory:")
    conn.execute(
        "CREATE TABLE message_attachments (conversationId TEXT, fileName TEXT, sentAt INTEGER, "
        "path TEXT, localKey TEXT, size INTEGER, version INTEGER, error TEXT)"
    )
    conn.executemany(
        "INSERT INTO message_attachments VALUES (?, ?, ?, ?, ?, ?, ?, ?)",
        [(conversation_id, *row) for row in rows],
    )
    conn.commit()
    return conn


def test_candidate_rows_filters_by_marker_date_and_extension():
    target = date(2026, 10, 1)
    same_day = _epoch_ms(datetime(2026, 10, 1, 10, 0))
    other_day = _epoch_ms(datetime(2026, 10, 2, 10, 0))
    conn = _make_db([
        ("БЧС Підрозділ1 01.10.2026.xlsx", same_day, "a/b", "key1", 10, 2, None),
        ("БЧС Підрозділ1 02.10.2026.xlsx", other_day, "a/c", "key2", 10, 2, None),  # не той день
        ("Якийсь протокол 01.10.2026.docx", same_day, "a/d", "key3", 10, 2, None),  # не .xlsx
        ("Список особового складу 01.10.2026.xlsx", same_day, "a/e", "key4", 10, 2, None),  # немає "БЧС"
    ])

    rows = _candidate_rows(conn.cursor(), "cid", target)

    assert [row["fileName"] for row in rows] == ["БЧС Підрозділ1 01.10.2026.xlsx"]


def test_candidate_rows_excludes_errored_or_not_yet_downloaded_attachments():
    target = date(2026, 10, 1)
    same_day = _epoch_ms(datetime(2026, 10, 1, 10, 0))
    conn = _make_db([
        ("БЧС Підрозділ1 01.10.2026.xlsx", same_day, None, "key1", 10, 2, None),  # path NULL - ще не завантажено
        ("БЧС Підрозділ2 01.10.2026.xlsx", same_day, "a/b", "key2", 10, 2, "щось пішло не так"),  # error
        ("БЧС Підрозділ4 01.10.2026.xlsx", same_day, "a/c", "key3", 10, 2, None),  # ОК
    ])

    rows = _candidate_rows(conn.cursor(), "cid", target)

    assert [row["fileName"] for row in rows] == ["БЧС Підрозділ4 01.10.2026.xlsx"]


def test_candidate_rows_only_looks_at_the_given_conversation():
    target = date(2026, 10, 1)
    same_day = _epoch_ms(datetime(2026, 10, 1, 10, 0))
    conn = _make_db([("БЧС Підрозділ1 01.10.2026.xlsx", same_day, "a/b", "key1", 10, 2, None)], conversation_id="other-cid")

    rows = _candidate_rows(conn.cursor(), "cid", target)

    assert rows == []


# --- _save_attachment -----------------------------------------------------

def test_save_attachment_plain_copies_a_pre_v2_attachment(tmp_path):
    source_dir = tmp_path / "signal"
    attachments_dir = source_dir / "attachments.noindex" / "sub"
    attachments_dir.mkdir(parents=True)
    (attachments_dir / "raw.bin").write_bytes(b"xlsx bytes")
    dest_dir = tmp_path / "dest"
    dest_dir.mkdir()
    row = {"fileName": "БЧС Підрозділ1 01.10.2026.xlsx", "path": "sub/raw.bin", "version": 1, "size": 10, "localKey": ""}

    assert _save_attachment(str(source_dir), str(dest_dir), row) is True
    assert (dest_dir / row["fileName"]).read_bytes() == b"xlsx bytes"


def test_save_attachment_decrypts_a_v2_attachment(tmp_path, monkeypatch):
    dest_dir = tmp_path / "dest"
    dest_dir.mkdir()
    row = {"fileName": "БЧС Підрозділ1 01.10.2026.xlsx", "path": "raw.bin", "version": 2, "size": 10, "localKey": "k"}

    def _fake_decrypt(att, src_path, dst_path):
        with open(dst_path, "wb") as fh:
            fh.write(b"decrypted")

    monkeypatch.setattr(signal_bchs, "decrypt_attachment", _fake_decrypt)

    assert _save_attachment(str(tmp_path / "signal"), str(dest_dir), row) is True
    assert (dest_dir / row["fileName"]).read_bytes() == b"decrypted"


def test_save_attachment_returns_false_without_raising_when_decrypt_fails(tmp_path, monkeypatch):
    row = {"fileName": "БЧС Підрозділ1 01.10.2026.xlsx", "path": "raw.bin", "version": 2, "size": 10, "localKey": "k"}
    monkeypatch.setattr(signal_bchs, "decrypt_attachment", lambda att, src_path, dst_path: (_ for _ in ()).throw(ValueError("MAC mismatch")))

    assert _save_attachment(str(tmp_path / "signal"), str(tmp_path / "dest"), row) is False


def test_save_attachment_returns_false_when_the_source_file_is_missing(tmp_path):
    row = {"fileName": "БЧС Підрозділ1 01.10.2026.xlsx", "path": "raw.bin", "version": 0, "size": 10, "localKey": ""}

    assert _save_attachment(str(tmp_path / "signal"), str(tmp_path / "dest"), row) is False


# --- _signal_source_dir ---------------------------------------------------

def test_signal_source_dir_returns_the_signal_folder_when_it_looks_installed(tmp_path, monkeypatch):
    monkeypatch.setenv("APPDATA", str(tmp_path))
    signal_dir = tmp_path / "Signal"
    signal_dir.mkdir()
    (signal_dir / "config.json").write_text("{}")

    assert signal_bchs._signal_source_dir() == str(signal_dir)


# --- fetch_bchs_files (помилки верхнього рівня) ---------------------------

def test_fetch_bchs_files_raises_when_appdata_is_not_set(monkeypatch):
    monkeypatch.delenv("APPDATA", raising=False)

    with pytest.raises(SignalFetchError, match="APPDATA"):
        fetch_bchs_files(date(2026, 10, 1), "dest")


def test_fetch_bchs_files_raises_when_signal_is_not_installed(tmp_path, monkeypatch):
    monkeypatch.setenv("APPDATA", str(tmp_path))  # немає Signal/config.json

    with pytest.raises(SignalFetchError, match="Signal Desktop"):
        fetch_bchs_files(date(2026, 10, 1), "dest")


def test_fetch_bchs_files_raises_when_the_group_is_not_found(monkeypatch):
    class _FakeDb:
        def close(self):
            pass

    monkeypatch.setattr(signal_bchs, "_signal_source_dir", lambda: "src")
    monkeypatch.setattr(signal_bchs, "_open_db", lambda source_dir: (_FakeDb(), object()))
    monkeypatch.setattr(signal_bchs, "_find_conversation_id", lambda cursor, group_name: None)

    with pytest.raises(SignalFetchError, match="не знайдено"):
        fetch_bchs_files(date(2026, 10, 1), "dest")


def test_fetch_bchs_files_closes_the_db_even_when_the_group_is_not_found(monkeypatch):
    closed = []

    class _FakeDb:
        def close(self):
            closed.append(True)

    monkeypatch.setattr(signal_bchs, "_signal_source_dir", lambda: "src")
    monkeypatch.setattr(signal_bchs, "_open_db", lambda source_dir: (_FakeDb(), object()))
    monkeypatch.setattr(signal_bchs, "_find_conversation_id", lambda cursor, group_name: None)

    with pytest.raises(SignalFetchError):
        fetch_bchs_files(date(2026, 10, 1), "dest")

    assert closed == [True]


def test_fetch_bchs_files_returns_only_the_rows_that_were_saved_successfully(monkeypatch):
    class _FakeDb:
        def close(self):
            pass

    sent_at = _epoch_ms(datetime(2026, 10, 1, 9, 0))
    rows = [
        {"fileName": "БЧС Підрозділ1 01.10.2026.xlsx", "sentAt": sent_at},
        {"fileName": "БЧС Підрозділ2 01.10.2026.xlsx", "sentAt": sent_at},
    ]
    saved_calls = []

    def _fake_save(source_dir, dest_dir, row):
        saved_calls.append(row["fileName"])
        return row["fileName"] == "БЧС Підрозділ1 01.10.2026.xlsx"

    monkeypatch.setattr(signal_bchs, "_signal_source_dir", lambda: "src")
    monkeypatch.setattr(signal_bchs, "_open_db", lambda source_dir: (_FakeDb(), object()))
    monkeypatch.setattr(signal_bchs, "_find_conversation_id", lambda cursor, group_name: "cid")
    monkeypatch.setattr(signal_bchs, "_candidate_rows", lambda cursor, cid, target_date, since: rows)
    monkeypatch.setattr(signal_bchs, "_save_attachment", _fake_save)

    result = fetch_bchs_files(date(2026, 10, 1), "dest")

    assert result == ["БЧС Підрозділ1 01.10.2026.xlsx"]
    assert saved_calls == ["БЧС Підрозділ1 01.10.2026.xlsx", "БЧС Підрозділ2 01.10.2026.xlsx"]


# --- підрозділ, який за обрану дату ще не надіслав файл ----------------------

def _fetch_from(monkeypatch, files, target, broken=()):
    """fetch_bchs_files по вигаданій групі з files [(назва, коли надіслано)] з
    підрозділами "альфа", "браво", "чарлі"; файли з broken не зберігаються.
    Повертає (збережені, earlier)."""
    db = _make_db([(name, _epoch_ms(sent), "p", "k", 10, 2, None) for name, sent in files])
    subdivisions = ("альфа", "браво", "чарлі")
    monkeypatch.setattr(signal_bchs, "file_subdivision",
                        lambda name: bchs_subdivisions.file_subdivision(name, subdivisions))
    monkeypatch.setattr(signal_bchs, "missing_subdivisions",
                        lambda names: bchs_subdivisions.missing_subdivisions(names, subdivisions))
    monkeypatch.setattr(signal_bchs, "_signal_source_dir", lambda: "src")
    monkeypatch.setattr(signal_bchs, "_open_db", lambda source_dir: (db, db.cursor()))
    monkeypatch.setattr(signal_bchs, "_find_conversation_id", lambda cursor, group_name: "cid")
    monkeypatch.setattr(signal_bchs, "_save_attachment",
                        lambda source_dir, dest_dir, row: row["fileName"] not in broken)
    earlier = {}
    return fetch_bchs_files(target, "dest", earlier=earlier), earlier


def test_a_subdivision_without_a_file_for_the_date_gets_its_latest_earlier_one(monkeypatch):
    """Реальний випадок 29.12.2026: ОБЛІК згенеровано раніше, ніж частина
    підрозділів надіслала файл за день, - у їхніх людей не було категорій
    виплат за жоден день (0 днів "100" на аркуші "Розрахунок")."""
    fetched, earlier = _fetch_from(monkeypatch, [
        ("БЧС Альфа 28.12.xlsx", datetime(2026, 12, 28, 12)),  # не потрібен: є за обрану дату
        ("БЧС Альфа 29.12.xlsx", datetime(2026, 12, 29, 9)),
        ("БЧС Браво 27.12.xlsx", datetime(2026, 12, 27, 12)),
        ("БЧС Браво 28.12.xlsx", datetime(2026, 12, 28, 12)),
        ("БЧС Браво 27.12 виправлений.xlsx", datetime(2026, 12, 28, 18)),  # пізніше, але про вчора
        ("БЧС Браво 30.12.xlsx", datetime(2026, 12, 30, 9)),  # після обраної дати
        ("БЧС Чарлі 30.11.xlsx", datetime(2026, 11, 30, 9)),  # минулий місяць
        ("БЧС невідомий 28.12.xlsx", datetime(2026, 12, 28, 9)),
    ], date(2026, 12, 29))

    assert fetched == ["БЧС Альфа 29.12.xlsx", "БЧС Браво 28.12.xlsx"]
    assert earlier == {"БЧС Браво 28.12.xlsx": date(2026, 12, 28)}


def test_a_file_of_the_date_that_fails_to_open_is_replaced_by_the_earlier_one(monkeypatch):
    fetched, earlier = _fetch_from(monkeypatch, [
        ("БЧС Альфа 28.12.xlsx", datetime(2026, 12, 28, 12)),
        ("БЧС Альфа 29.12.xlsx", datetime(2026, 12, 29, 9)),
    ], date(2026, 12, 29), broken=("БЧС Альфа 29.12.xlsx",))

    assert fetched == ["БЧС Альфа 28.12.xlsx"]
    assert earlier == {"БЧС Альфа 28.12.xlsx": date(2026, 12, 28)}


def test_find_conversation_id_matches_the_group_by_name_or_profile_name():
    db = sqlite3.connect(":memory:")
    cursor = db.cursor()
    cursor.execute("CREATE TABLE conversations (id TEXT, name TEXT, profileName TEXT)")
    cursor.executemany("INSERT INTO conversations VALUES (?, ?, ?)",
                       [("c1", "Група1", None), ("c2", None, "Група2")])

    assert signal_bchs._find_conversation_id(cursor, "Група1") == "c1"
    assert signal_bchs._find_conversation_id(cursor, "Група2") == "c2"
    assert signal_bchs._find_conversation_id(cursor, "Інша група") is None


def test_open_db_unlocks_the_signal_database_with_its_key(tmp_path, monkeypatch):
    executed = []

    class _FakeCursor:
        def execute(self, statement):
            executed.append(statement)

    class _FakeDb:
        def cursor(self):
            return _FakeCursor()

    connected = []
    monkeypatch.setattr(signal_bchs.crypto, "get_key", lambda appdir, password: "abcd")
    monkeypatch.setattr(signal_bchs.dbapi2, "connect", lambda path: connected.append(path) or _FakeDb())

    db, cursor = signal_bchs._open_db(str(tmp_path))

    assert isinstance(db, _FakeDb) and isinstance(cursor, _FakeCursor)
    assert connected == [str(tmp_path / "sql" / "db.sqlite")]
    assert executed[0] == "PRAGMA KEY = \"x'abcd'\""


def test_open_db_explains_a_key_that_cannot_be_decrypted(tmp_path, monkeypatch):
    def _broken_key(appdir, password):
        raise RuntimeError("bad key")

    monkeypatch.setattr(signal_bchs.crypto, "get_key", _broken_key)

    with pytest.raises(SignalFetchError, match="bad key"):
        signal_bchs._open_db(str(tmp_path))
