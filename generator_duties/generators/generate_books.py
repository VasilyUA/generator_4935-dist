"""Пункт меню "Згенерувати документи": дві книги (функціональні й посадові
обов'язки) з одного book_builder - відрізняються лише аркуш таблиці й назви."""
import math
import os
from dataclasses import dataclass, field
from datetime import date

from constants import BLANK_ROWS_MIN, BLANK_ROWS_SHARE, BOOKS
from content.duties_table import SheetDuties
from content.positions import find_commander
from generators.book_builder import BookInput, Signer, build_book
from generators.lantern import lantern_lines
from generators.word_finalize import (
    STEP_COUNT, STEP_OPEN, STEP_PAGINATE, STEP_SAVE, FinalizeError, finalize_with_word, finalize_without_word,
)
from utils.docx_utils import save_docx_safely
from utils.names import signature_name
from utils.progress import NoProgress

# Частки часу однієї книги для індикатора поступу (сума - BOOK_UNITS; заміряно
# на штаті ~700 посад, ~33 с на книгу: складання ~10 с, Word відкриває ~3,5 с,
# розбиває на сторінки ~5,5 с, рахує ~8,5 с, звіряє ЗМІСТ і зберігає ~5,5 с).
# Скільки лишилось, індикатор рахує сам - за швидкістю досі.
BUILD_UNITS = 30
SAVE_UNITS = 1
WORD_STEPS = (
    (STEP_OPEN, "Word відкриває книгу", 11),
    (STEP_PAGINATE, "Word розбиває на сторінки", 17),
    (STEP_COUNT, "Word рахує сторінки і ЗМІСТ", 25),
    (STEP_SAVE, "Word звіряє ЗМІСТ, зберігає", 16),
)
BOOK_UNITS = BUILD_UNITS + SAVE_UNITS + sum(weight for _, _, weight in WORD_STEPS)


def progress_total():
    """Загальна вага генерації - для utils.progress.Progress."""
    return BOOK_UNITS * len(BOOKS)


@dataclass
class BookResult:
    path: str
    sheet: str
    review: object
    unknown_sections: list = field(default_factory=list)
    stale: list = field(default_factory=list)
    missing_sets: list = field(default_factory=list)
    blank_rows: int = 0
    pages: int = 0
    sheets: int = 0
    finalize_error: str = ""


def make_signer(positions, data):
    """Комбат для підписів: зі штату (посада "Командир батальйону"), будь-яке
    непорожнє поле налаштувань (signer, не «зі штату») перекриває знайдене."""
    unit = data.get("unit") or {}
    override = data.get("signer") or {}
    slot = find_commander(positions)
    signer = Signer()
    if slot is not None:
        position = slot.position
        unit_genitive = unit.get("MILITARY_UNIT_GENITIVE", "")
        if unit_genitive and unit_genitive.lower() not in position.lower():
            position = f"{position} {unit_genitive}"
        signer = Signer(position, slot.rank, signature_name(slot.pib))
    return Signer(
        override.get("position") or signer.position,
        override.get("rank") or signer.rank,
        override.get("name") or signer.name,
    )


def blank_rows(data, slots_count):
    """Порожні рядки листа ознайомлення: налаштування (blank_rows), інакше
    BLANK_ROWS_SHARE від кількості посад (вгору до десятків), не менше BLANK_ROWS_MIN."""
    configured = data.get("blank_rows")
    if isinstance(configured, int) and not isinstance(configured, bool) and configured >= 0:
        return configured
    return max(BLANK_ROWS_MIN, math.ceil(slots_count * BLANK_ROWS_SHARE / 10) * 10)


def _word_step_reporter(progress, book, start):
    """on_step для finalize: крок Word → етап і зроблена вага."""
    offsets, offset = {}, start
    for name, label, weight in WORD_STEPS:
        offsets[name] = (label, offset)
        offset += weight

    def on_step(name):
        label, done = offsets.get(name, (name, start))
        progress.update(f"{book}: {label}", done)
    return on_step


def generate_books(positions, table, sources, data, year, output_dir, finalize=finalize_with_word, progress=None):
    """finalize(шлях, двосторонній друк, on_step) → (сторінок, аркушів);
    progress - utils.progress.Progress (update(етап, зроблена вага з progress_total()))."""
    progress = progress or NoProgress()
    signer = make_signer(positions, data)
    position_keys = {position.key for position in positions}
    # Витяг - з самого Статуту (чинна редакція); зі зразка - лише якщо Статуту немає.
    extract = sources.extract or (sources.sample.extract if sources.sample else [])
    blank = blank_rows(data, sum(len(position.slots) for position in positions))
    lantern = lantern_lines(data.get("lantern"), date.today())
    results = []
    for number, spec in enumerate(BOOKS):
        book, start = spec["sheet"], number * BOOK_UNITS
        duties = SheetDuties(table, spec["sheet"])

        def on_build(share, book=book, start=start):
            progress.update(f"{book}: складаю книгу", start + BUILD_UNITS * share)

        on_build(0)
        doc, review = build_book(BookInput(spec, year, data.get("unit") or {}, signer, positions, duties, extract,
                                           sources.regulation, blank, data.get("approver") or {}, lantern), on_build)
        path = os.path.join(output_dir, spec["file_name"].format(year=year))
        progress.update(f"{book}: зберігаю", start + BUILD_UNITS)
        save_docx_safely(doc, path)
        result = BookResult(
            path, spec["sheet"], review, duties.unknown_sections,
            [row.title for row in table.positions if row.key not in position_keys],
            [(position.title, name) for position in positions if (name := duties.missing_set_name(position.key))],
            blank,
        )
        word_start = start + BUILD_UNITS + SAVE_UNITS
        try:
            result.pages, result.sheets = finalize(path, bool(data.get("duplex")),
                                                   _word_step_reporter(progress, book, word_start))
        except FinalizeError as e:
            result.finalize_error = str(e)
            finalize_without_word(path)
        progress.update(f"{book}: готово", start + BOOK_UNITS)
        results.append(result)
    return results, signer


def review_lines(results, signer, warnings=()):
    """Усе, що варто перевірити, - для консолі й Потребує_ручної_перевірки.txt."""
    lines = [f"- {warning}" for warning in warnings]
    if not signer.name:
        lines.append("- Комбата не знайдено в штаті (посада «Командир батальйону») - підпис з прочерками; "
                     "можна вказати в НАЛАШТУВАННЯ.xlsx → «Підписант».")
    for result in results:
        review = result.review
        book = f"[{result.sheet}]"
        with_wrong_set = {title for title, _ in result.missing_sets}
        missing = [title for title in review.missing if title not in with_wrong_set]
        if missing:
            lines.append(f"- {book} Посади без набору обов'язків ({len(missing)}) - запустіть «Оновити таблицю»: "
                         + "; ".join(missing))
        for title, name in result.missing_sets:
            lines.append(f"- {book} Посада «{title}» посилається на набір «{name}», якого немає на аркуші "
                         f"«{result.sheet}» - виправте назву на аркуші «Посади».")
        if review.to_fill:
            lines.append(f"- {book} Є «ЗАПОВНИТИ» ({len(review.to_fill)} посад, у книзі - жовтим): "
                         + "; ".join(review.to_fill))
        if review.without_vos:
            lines.append(f"- {book} Без ВОС у штаті ({len(review.without_vos)}): " + "; ".join(review.without_vos))
        if result.stale:
            lines.append(f"- {book} Посади з таблиці, яких немає в штаті (у книгу не потрапили): " + "; ".join(result.stale))
        for _, set_name, section in result.unknown_sections:
            what = f"невідомий розділ «{section}»" if section else "пункт без розділу"
            lines.append(f"- {book} Набір «{set_name}»: {what} - пропущено.")
        if result.finalize_error:
            lines.append(f"- {book} {result.finalize_error}: відкрийте {os.path.basename(result.path)} і оновіть ЗМІСТ "
                         "(Ctrl+A, F9).")
    return lines
