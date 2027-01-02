import os
import sys
from datetime import date, datetime

from InquirerPy.prompts.list import ListPrompt

from constants import (
    DUTIES_BACKUP_FILE_NAME, DUTIES_FILE_NAME, LEGACY_DATA_FILE_NAME, OUTPUT_DIR, RESOURCES_DIR, REVIEW_FILE_NAME,
    SETTINGS_FILE_NAME,
)
from content.book_difference import difference_warnings
from content.duties_table import TableError, read_table
from content.positions import auto_suffixes, group_positions, unit_from_suffixes
from content.prefill import label_names
from content.regulation_draft import ensure_regulation_draft
from content.roster_reader import RosterError, read_roster
from content.sources import load_sources
from generators.generate_books import generate_books, progress_total, review_lines
from generators.update_table import positions_without_set, stale_positions, stale_sets, update_table
from utils.backup import backup_root, dated_folder, list_versions, next_version, save_version
from utils.folder_picker import pick_folder
from utils.logging_utils import print_green, print_purple, print_red
from utils.output_folder import clear_output_directory, open_file
from utils.progress import Progress
from utils.prompts import ask_choice, ask_text, ask_yes_no
from utils.settings_book import SHEET_POSITION_NAMES, SettingsError, add_position_names, load_settings

UPDATE_TABLE = "update"
GENERATE = "generate"
# Відповіді на питання про оновлення таблиці перед генерацією (_offer_update).
ADD_NEW = "add"
SYNC = "sync"
SKIP = "skip"

_CHOICES = [
    {"name": "Оновити таблицю обов'язків зі штату (resources/Обов'язки.xlsx)", "value": UPDATE_TABLE},
    {"name": "Згенерувати документи: функціональні + посадові обов'язки", "value": GENERATE},
]


def _load_data():
    try:
        data, message = load_settings(SETTINGS_FILE_NAME, LEGACY_DATA_FILE_NAME)
    except (SettingsError, OSError) as e:
        print_red(str(e))
        return None
    if message:
        print_green(message)
    return data


def _report_without_position(roster):
    """Рядки штату з кодом ВОС, але без повної назви посади - дописує їх у
    книгу налаштувань («Назви посад»), щоб користувач вписав назви."""
    rows = roster.without_position
    if not rows:
        return
    try:
        added = add_position_names(SETTINGS_FILE_NAME, [(index, short) for _, index, short in rows if index])
    except (SettingsError, OSError):
        added = 0
    print_red(f"У штаті {len(rows)} посад без повної назви - їх пропущено (люди на них не потрапили в книги). "
              f"Впишіть повні назви в {os.path.basename(SETTINGS_FILE_NAME)} → «{SHEET_POSITION_NAMES}»"
              + (f" (додано рядків: {added})." if added else "."))
    _print_list("Рядки штату", [f"рядок {row}: {short or '-'} ({index or 'без індексу'})" for row, index, short in rows])


def _print_list(title, items, limit=15):
    if not items:
        return
    print_purple(f"{title} ({len(items)}):")
    for item in items[:limit]:
        print_purple(f"  - {item}")
    if len(items) > limit:
        print_purple(f"  … ще {len(items) - limit}")


def _print_stale(table, positions):
    """Посади таблиці, яких немає в штаті, і тексти, що зникнуть разом з ними. → скільки посад."""
    stale = stale_positions(table, positions)
    _print_list(f"В {os.path.basename(DUTIES_FILE_NAME)} є посади, яких більше немає в штаті", stale)
    _print_list("Якщо їх прибрати, зникнуть і обов'язки, які є лише в них", stale_sets(table, positions))
    return len(stale)


def _update(positions, sources, remove=None, offer_to_open=True):
    """remove - чи прибрати з таблиці посади, яких немає в штаті; None - спитати, якщо вони є."""
    if remove is None:
        table = read_table(DUTIES_FILE_NAME, label_names(sources)) if os.path.isfile(DUTIES_FILE_NAME) else None
        stale = _print_stale(table, positions) if table else 0
        remove = bool(stale) and ask_yes_no(f"Видалити ці {stale} посад з таблиці?", default=False)
    result = update_table(DUTIES_FILE_NAME, DUTIES_BACKUP_FILE_NAME, positions, sources, remove_stale=remove)
    print_green(f"{'Створено' if result.created else 'Оновлено'} {result.path}"
                + ("" if result.created else f" (попередня копія - {os.path.basename(DUTIES_BACKUP_FILE_NAME)})"))
    if result.migrated:
        print_green("Таблицю перетворено на новий вигляд: аркуш «Посади» (кожна посада один раз) + набори обов'язків "
                    "без повторів.")
    print_green("Наборів обов'язків: " + ", ".join(f"{sheet} - {count}" for sheet, count in result.set_counts.items()))
    _print_list("Додано посад", result.added)
    _print_list("Підібрано обов'язки заново (було порожньо, лише «ЗАПОВНИТИ» або назва набору, якого немає)",
                result.refilled)
    _print_list("Обов'язки взято зі схожої посади - перевірте текст",
                [f"[{sheet}] {title} ← {similar}" for sheet, title, similar in result.by_analogy])
    _print_list("Видалено посад", result.removed)
    for sheet, titles in result.to_fill.items():
        _print_list(f"[{sheet}] Посади з «ЗАПОВНИТИ» - допишіть текст", titles)
    if offer_to_open and ask_yes_no(f"Відкрити {os.path.basename(DUTIES_FILE_NAME)}?", default=True):
        open_file(DUTIES_FILE_NAME)
    return 0


def _offer_update(table, positions, sources):
    """Штат змінився, а таблиця обов'язків ні - питає, чи оновити її перед
    генерацією. Типова відповідь нічого не видаляє. → чи таблицю оновлено."""
    file_name = os.path.basename(DUTIES_FILE_NAME)
    new = positions_without_set(table, positions)
    _print_list(f"У штаті є посади, для яких в {file_name} немає обов'язків", new)
    stale = _print_stale(table, positions)
    if not new and not stale:
        return False
    choices = []
    if new:
        choices.append((f"Так, додати нові посади ({len(new)})", ADD_NEW))
    if stale:
        choices.append((f"Так, додати нові ({len(new)}) і прибрати зайві ({stale})" if new
                        else f"Так, прибрати зайві посади ({stale})", SYNC))
    choices.append(("Ні, генерувати без оновлення", SKIP))
    answer = ask_choice(f"Оновити {file_name} зі штату?", choices, default=ADD_NEW if new else SKIP)
    if answer == SKIP:
        return False
    _update(positions, sources, remove=answer == SYNC, offer_to_open=False)
    return True


def _shown(path):
    """Шлях для консолі - з "/" (як його дає вікно вибору теки)."""
    return path.replace("\\", "/")


def _version_choice(dated_dir, version):
    saved = datetime.fromtimestamp(os.path.getmtime(os.path.join(dated_dir, version)))
    return f"{version} (збережено о {saved:%H:%M})", version


def _choose_version(dated_dir):
    """→ (версія, чи це перезапис): нова наступна версія або, якщо
    користувач хоче, одна з наявних за цей день."""
    versions = list_versions(dated_dir)
    if versions and ask_yes_no(f"У {_shown(dated_dir)} уже є: {', '.join(versions)}. Перезаписати одну з версій?",
                               default=False):
        choice = ask_choice("Яку версію перезаписати?", [_version_choice(dated_dir, v) for v in reversed(versions)])
        return choice, True
    return next_version(versions), False


def _backup_resources_and_output():
    """Знімок поточних resources/ і output/ в обрану теку (як у generator_timesheet):
    <тека>/Обов'язки_дд.мм.рррр/v1, v2, …"""
    folder = pick_folder("Оберіть папку, куди зберегти resources та output")
    if not folder:
        print_red("Папку не обрано - resources та output нікуди не збережено.")
        return
    dated_dir = dated_folder(backup_root(folder), date.today())
    version, overwrite = _choose_version(dated_dir)
    try:
        target = save_version(os.path.join(dated_dir, version), RESOURCES_DIR, OUTPUT_DIR)
    except OSError as e:
        print_red(f"Не вдалось зберегти: {e}")
    else:
        print_green(f"{'Перезаписано' if overwrite else 'Збережено в'} {_shown(target)}")


def _finish():
    """Питання наприкінці - після будь-якого пункту меню, навіть якщо він не вдався."""
    if os.path.isdir(OUTPUT_DIR) and os.listdir(OUTPUT_DIR) and ask_yes_no(f"Відкрити {OUTPUT_DIR}?", default=False):
        open_file(OUTPUT_DIR)
    if ask_yes_no("Зберегти resources та output в іншій папці?", default=False):
        _backup_resources_and_output()


def _default_year(today):
    """Рік, який пропонує програма. Книги готують наприкінці попереднього року
    або на початку свого: до липня - поточний рік, далі - наступний."""
    return today.year if today.month < 7 else today.year + 1


def _generate(positions, sources, data):
    table = read_table(DUTIES_FILE_NAME, label_names(sources)) if os.path.isfile(DUTIES_FILE_NAME) else None
    if table is None or table.legacy:
        print_purple(f"{'Ще немає' if table is None else 'Перетворюю'} {os.path.basename(DUTIES_FILE_NAME)} - "
                     f"{'створюю' if table is None else 'оновлюю'} її зі штату.")
        _update(positions, sources, offer_to_open=False)
        table = read_table(DUTIES_FILE_NAME, label_names(sources))
    elif _offer_update(table, positions, sources):
        table = read_table(DUTIES_FILE_NAME, label_names(sources))
    year = int(ask_text("На який рік:", default=_default_year(date.today()), validate=lambda t: t.strip().isdigit(),
                        invalid_message="❌ Рік - число, напр. 2027."))
    clear_output_directory(OUTPUT_DIR)
    print_green("Генерую книги (Word оновлює ЗМІСТ і рахує аркуші - близько хвилини)…")
    with Progress(progress_total()) as progress:
        results, signer = generate_books(positions, table, sources, data, year, OUTPUT_DIR, progress=progress)
    for result in results:
        pages = f" - сторінок {result.pages}, аркушів {result.sheets}" if result.pages else ""
        print_green(f"{result.path}{pages}")
    print_green(f"У листі ознайомлення - {results[0].blank_rows} порожніх рядків для нових в/с "
                f"(кількість - {os.path.basename(SETTINGS_FILE_NAME)} → «Порожніх рядків у листі ознайомлення»).")
    lines = review_lines(results, signer, sources.warnings + difference_warnings(table, positions))
    if lines:
        path = os.path.join(OUTPUT_DIR, REVIEW_FILE_NAME)
        with open(path, "w", encoding="utf-8") as f:
            f.write("\n".join(lines) + "\n")
        print_purple(f"Що перевірити ({len(lines)}) - {path}")
    return 0


def main():
    data = _load_data()
    if data is None:
        return 1
    choice = ListPrompt(message="Що зробити?", choices=_CHOICES, default=GENERATE).execute()
    code = _run(choice, data)
    _finish()
    return code


def _run(choice, data):
    try:
        roster = read_roster(RESOURCES_DIR, data.get("roster"))
    except RosterError as e:
        print_red(str(e))
        return 1
    _report_without_position(roster)
    suffixes = (data.get("roster") or {}).get("position_suffixes") or auto_suffixes(roster.slots)
    unit = data.setdefault("unit", {})
    for key, value in unit_from_suffixes(suffixes).items():
        if not unit.get(key):
            unit[key] = value
    # У листі ознайомлення - повна посада ("… 0 батальйону"),
    # без лише військової частини.
    unit_genitive = unit.get("MILITARY_UNIT_GENITIVE", "")
    positions = group_positions(roster.slots, suffixes, [unit_genitive] if unit_genitive else [])
    vacant = sum(1 for slot in roster.slots if slot.vacant)
    print_green(f"Штат: {os.path.basename(roster.path)} (аркуш «{roster.sheet}», колонка посади «{roster.headers['position']}») - "
                f"посад {len(roster.slots)}, з них вакантних {vacant}; унікальних посад {len(positions)}.")
    if suffixes:
        print_green("З назв посад прибирається: " + ", ".join(f"«{suffix}»" for suffix in suffixes))
    try:
        draft = ensure_regulation_draft(RESOURCES_DIR, positions, roster.slots, data, suffixes)
    except PermissionError as e:
        print_red(str(e))
        draft = None
    if draft:
        print_green(f"Створено чернетку Положення про батальйон зі структури штату: {draft} - перегляньте й допрацюйте "
                    f"її у Word (програма її більше не перезаписує).")
    sources = load_sources(RESOURCES_DIR, without_navy=bool(data.get("statute_without_navy")))
    if sources.used_files:
        print_green("Джерела: " + ", ".join(os.path.basename(path) for path in sources.used_files))
    for warning in sources.warnings:
        print_purple(f"  - {warning}")
    try:
        if choice == UPDATE_TABLE:
            return _update(positions, sources)
        return _generate(positions, sources, data)
    except (TableError, PermissionError) as e:
        print_red(str(e))
        return 1


if __name__ == "__main__":
    sys.exit(main())
