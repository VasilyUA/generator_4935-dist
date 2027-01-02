import os
import re
import sys
from datetime import datetime
from glob import glob
from pathlib import Path

# Додаємо корінь проєкту в sys.path
sys.path.append(str(Path(__file__).resolve().parent.parent))

import pytest

from constants import (
    PERSONEL_LIST_FILE_NAME,
    PERSONEL_LIST_SHEET_NAME,
    PERSONEL_LIST_COLUMNS_LETTERS,
    ACQUAINTANCE_PEOPLE,
    COMMANDER_TITLE,
    PRIDANI_SHEET_NAME,
    OUTPUT_DIR_BR,
    HIGHER_COMMANDER_TITLE,
    MONTH,
    YEAR,
)
from helpers import read_datafile, find_higher_commander, date_to_str
from content.br_flags import always_in_br
from content.entry_exit import combat_key
from content.money_report_helpers import _is_not_paid_value
from content.officials import tvo_rows
from utils.excel_reader import PERSONEL_LIST_FALLBACK_SHEET_NAMES, read_optional_pridani_sheet
from helpers_for_TEST_WORK import read_docx_text

_FILENAME_DATE_RE = re.compile(r"ЩОДЕННА (\d{2}\.\d{2}\.\d{4})\.docx$")

# Особовий склад у документі завжди записаний як "ПРІЗВИЩЕ Ім'я По-батькові;"
# (прізвище ВЕЛИКИМИ літерами, ім'я/по-батькові — Titlecase, одразу перед ";").
# Це дозволяє надійно витягнути саме ПІБ з тексту документа, не плутаючи його
# з званням (завжди мало написане) чи короткими підписами (без ";").
# Прізвище великими: може починатися однією літерою перед апострофом чи дефісом
# (РЕГРЕСІЯ, реальний випадок: "П'ЯНИК" читалось як "ЯНИК" - "немає в обліку").
_PIB_ENTRY_RE = re.compile(
    r"([А-ЯЁЇЄІҐ](?:[А-ЯЁЇЄІҐ]|['ʼ’-](?=[А-ЯЁЇЄІҐ]))+\s+[А-ЯЁЇЄІҐ][а-яёїєіґ'ʼ’-]+(?:\s+[А-ЯЁЇЄІҐ][а-яёїєіґ'ʼ’-]+)?)\s*;"
)


def _existing_daily_br_files():
    if not os.path.isdir(OUTPUT_DIR_BR):
        return []
    found = []
    for path in glob(os.path.join(OUTPUT_DIR_BR, "*ЩОДЕННА *.docx")):
        if os.path.basename(path).startswith("~$"):
            continue  # тимчасовий lock-файл Word (документ відкритий), не справжній docx
        match = _FILENAME_DATE_RE.search(os.path.basename(path))
        if match:
            found.append((path, match.group(1)))
    return found


def _generated_after_roster(files):
    """Лише документи, згенеровані ПІСЛЯ останньої зміни ОБЛІК.xlsx: документ,
    зібраний зі старого обліку (до заміни чи редагування файлу), природно
    містить ПІБ, яких у новому обліку немає, - звіряти його з новим обліком
    немає сенсу, такий документ треба перегенерувати."""
    try:
        roster_mtime = os.path.getmtime(PERSONEL_LIST_FILE_NAME)
    except OSError:
        return list(files)
    return [(path, date_str) for path, date_str in files if os.path.getmtime(path) >= roster_mtime]


def _pridani_sheet_pib_valid_for_date(col_name):
    """Аркуш "ПРИДАНІ" У САМОМУ ОБЛІК.xlsx - people тут можуть з'явитись у щоденному БР
    ЛИШЕ якщо мають бойовий статус (100/70/170) САМЕ за цю дату (як і звичайний
    особовий склад) - process_generate_br.py об'єднує ці рядки з rows_with_data
    ще ДО побудови БР, тож фільтр той самий (_COMBAT_CELL_VALUES)."""
    return {row['ПІБ'] for row in _ROWS_WITH_PRIDANI_SHEET_DATA if _on_positions(row, col_name)}


def _on_positions(row, col_name):
    """Хто має бути в щоденному БР за день: рівно 100, 70 чи 170 (combat_key) або людина зі списку "Завжди в
    БР" у день статусу невиплати. Пункти виплат "100_ВПБП", "10_МЕД" тощо - не позиції: колись програма брала й
    їх, а ця перевірка мала той самий перелік і тому мовчала."""
    value = row.get(col_name)
    return combat_key(value) is not None or (_is_not_paid_value(value) and always_in_br(row))


_DAILY_BR_FILES = _existing_daily_br_files()
_PERSONEL_DATA = read_datafile(
    PERSONEL_LIST_FILE_NAME, PERSONEL_LIST_SHEET_NAME, PERSONEL_LIST_COLUMNS_LETTERS,
    extra_fallback_sheet_names=PERSONEL_LIST_FALLBACK_SHEET_NAMES,
)
_ROWS_WITH_DATA = _PERSONEL_DATA.get("rows", [])
_COLUMNS = _PERSONEL_DATA.get("columns", [])
# ТВО - з книги налаштувань (аркуш "Доведення"), як і в user_input.py.
_ROWS_WITH_TVO_DATA = tvo_rows(ACQUAINTANCE_PEOPLE, _ROWS_WITH_DATA, HIGHER_COMMANDER_TITLE, COMMANDER_TITLE)
_ROWS_WITH_PRIDANI_SHEET_DATA = read_optional_pridani_sheet(PERSONEL_LIST_FILE_NAME, PRIDANI_SHEET_NAME, MONTH, YEAR)


def test_no_unexpected_pib_in_daily_br():
    """Зворотна перевірка: кожен ПІБ, що фактично присутній у документі ЩОДЕННА,
    має або мати бойовий статус (100/70/170) в ОБЛІК.xlsx за дату документа, або
    бути дійсним приданим на цю дату (аркуш "ПРИДАНІ" У САМОМУ ОБЛІК.xlsx), або
    значитись у ТВО (НАЛАШТУВАННЯ.xlsx, таблиця "Хто ознайомлюється", "ТВО з/по").
    Якщо ні — це "зайвий" ПІБ: або він є в ОБЛІК.xlsx, але без бойового статусу
    (помилка-попередження), або його там взагалі немає (жорсткий фейл)."""
    if not _DAILY_BR_FILES:
        pytest.skip(f"Немає жодного згенерованого документа ЩОДЕННА в {OUTPUT_DIR_BR} — спочатку запустіть python index.py")
    fresh_files = _generated_after_roster(_DAILY_BR_FILES)
    if not fresh_files:
        pytest.skip(
            f"Усі документи ЩОДЕННА в {OUTPUT_DIR_BR} згенеровані ДО останньої зміни {PERSONEL_LIST_FILE_NAME} — "
            "перегенеруйте їх (python index.py), щоб звірити ПІБ з поточним обліком"
        )

    # .strip() - РЕГРЕСІЯ (реальний випадок): ПІБ у реальному ОБЛІК.xlsx може мати
    # випадковий пробіл на кінці комірки - без цього такий ПІБ не збігається сам із
    # собою між цим словником/множинами (з файлу, не обрізано) і текстом документа
    # (_PIB_ENTRY_RE, regex обрізає trailing-пробіл перед ";" сам), і людина мовчки
    # вважається "зайвою"/"невідомою", хоч насправді вона є в обліку з тим самим
    # бойовим статусом.
    main_roster = {row['ПІБ'].strip(): row for row in _ROWS_WITH_DATA if row.get('ПІБ')}
    tvo_pib = {row['ПІБ'].strip() for row in _ROWS_WITH_TVO_DATA if row.get('ПІБ')}

    for path_to_file, date_str in fresh_files:
        col_name = next((c for c in _COLUMNS if isinstance(c, datetime) and date_to_str(c) == date_str), None)
        if col_name is None:
            # Файл за місяць, який ЗАРАЗ не завантажено в ОБЛІК.xlsx (напр.
            # застарілий документ у OUTPUT_DIR_BR з ПОПЕРЕДНЬОГО запуску,
            # коли був обраний інший місяць) - ця перевірка стосується ЛИШЕ
            # файлів ПОТОЧНОГО завантаженого місяця, тож старий файл просто
            # пропускається, а не вважається помилкою (ОБЛІК.xlsx природно
            # не має колонки за місяць, який уже позаду).
            continue

        higher_commander_data = find_higher_commander(_ROWS_WITH_TVO_DATA, _ROWS_WITH_DATA, HIGHER_COMMANDER_TITLE, col_name)
        expected_pib = {
            row['ПІБ'].strip() for row in _ROWS_WITH_DATA
            if _on_positions(row, col_name) and row.get('ПОСАДА') != higher_commander_data.get('ПОСАДА')
        }
        valid_pridani_sheet_pib = _pridani_sheet_pib_valid_for_date(col_name)

        generated_text = read_docx_text(path_to_file)
        candidates = {m.strip() for m in _PIB_ENTRY_RE.findall(generated_text)}

        extra_wrong_status = []
        unknown_pib = []
        for pib in candidates:
            if pib in expected_pib or pib in valid_pridani_sheet_pib or pib in tvo_pib:
                continue
            if pib in main_roster:
                actual_status = main_roster[pib].get(col_name)
                extra_wrong_status.append(f"{pib} (статус за {date_str}: {actual_status!r}, не бойовий)")
            else:
                unknown_pib.append(pib)

        assert not extra_wrong_status, (
            f"У документі {path_to_file} є зайві ПІБ без бойового статусу за {date_str}: " + "; ".join(extra_wrong_status)
        )
        assert not unknown_pib, (
            f"У документі {path_to_file} є ПІБ, яких немає в {PERSONEL_LIST_FILE_NAME}: " + "; ".join(unknown_pib)
        )


@pytest.mark.parametrize("text, expected", [
    ("солдат П'ЯТИЙ П'ятий П'ятович ;", "П'ЯТИЙ П'ятий П'ятович"),
    ("матрос ІВАНЕНКО-ПЕТРЕНКО Іван Іванович;", "ІВАНЕНКО-ПЕТРЕНКО Іван Іванович"),
    ("сержант ПЕРШИЙ Перший;", "ПЕРШИЙ Перший"),
])
def test_pib_entry_keeps_apostrophe_surnames_whole(text, expected):
    assert [match.strip() for match in _PIB_ENTRY_RE.findall(text)] == [expected]


def test_generated_after_roster_skips_stale_documents(tmp_path, monkeypatch):
    """Документ, старший за ОБЛІК.xlsx, у звірку ПІБ не потрапляє."""
    roster, old, new = tmp_path / "облік.xlsx", tmp_path / "старий.docx", tmp_path / "новий.docx"
    for path, moment in ((old, 1_000), (roster, 2_000), (new, 3_000)):
        path.write_bytes(b"x")
        os.utime(path, (moment, moment))
    monkeypatch.setitem(globals(), "PERSONEL_LIST_FILE_NAME", str(roster))
    assert _generated_after_roster([(str(old), "01.10.2026"), (str(new), "02.10.2026")]) == [(str(new), "02.10.2026")]
    monkeypatch.setitem(globals(), "PERSONEL_LIST_FILE_NAME", str(tmp_path / "немає.xlsx"))
    assert _generated_after_roster([(str(old), "01.10.2026")]) == [(str(old), "01.10.2026")]
