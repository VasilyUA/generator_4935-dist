"""Пункт меню "Оновити таблицю обов'язків зі штату": на аркуші "Посади" -
рівно ті посади, що є в штаті, у порядку штату; кожна посада посилається на
набір обов'язків для кожної книги.

- нова посада → набір з джерел (prefill); такий самий набір, що вже є, не
  дублюється - посада посилається на нього; немає тексту в джерелах - набір
  схожої посади, переписаний під нову (similar_position);
- посада, чий набір ще лише "ЗАПОВНИТИ" (і більше нікому не потрібен), не
  вказаний або не існує → заповнюється заново (refilled);
- набори, на які посилаються посади, і "Для всіх" програма не змінює;
- посади, яких немає в штаті, видаляються лише за згодою (remove_stale), а
  разом з ними - набори, які після цього нікому не потрібні;
- таблиця старого формату перетворюється (migrated)."""
import os
import shutil
from dataclasses import dataclass, field

from content.duties_table import ALL_KEY, SHEET_NAMES, DutiesTable, PositionRow, read_table, write_table
from content.positions import compare_key
from content.prefill import common_set, label_names, prefill_set
from content.similar_position import find_similar, similar_set


@dataclass
class UpdateResult:
    path: str
    created: bool = False
    migrated: bool = False
    added: list = field(default_factory=list)
    refilled: list = field(default_factory=list)
    # [(аркуш, посада, схожа посада, з якої взято текст)]
    by_analogy: list = field(default_factory=list)
    removed: list = field(default_factory=list)
    stale_kept: list = field(default_factory=list)
    to_fill: dict = field(default_factory=dict)
    set_counts: dict = field(default_factory=dict)


def positions_without_set(table, positions):
    """Посади штату, яким оновлення підбере обов'язки: їх немає на аркуші "Посади"
    або там не вказано набору для якоїсь із книг."""
    rows = {row.key: row for row in table.positions}
    return [position.title for position in positions
            if (row := rows.get(position.key)) is None or not all(row.sets.get(sheet) for sheet in SHEET_NAMES)]


def stale_positions(table, positions):
    """Посади з аркуша "Посади", яких немає в штаті - назви як у таблиці."""
    keys = {position.key for position in positions}
    return [row.title for row in table.positions if row.key not in keys]


def stale_sets(table, positions):
    """Набори, які зникнуть разом з посадами, яких немає в штаті (remove_stale):
    посади штату ними не користуються. → ["назва (аркуш)", …]"""
    keys = {position.key for position in positions}
    names = []
    for sheet in SHEET_NAMES:
        needed = {ALL_KEY} | {compare_key(row.sets.get(sheet, "")) for row in table.positions if row.key in keys}
        for key in _used_keys(table, sheet):
            if key not in needed and key in table.sets[sheet]:
                names.append(f"{table.sets[sheet][key].name} ({sheet})")
    return names


def _used_keys(table, sheet):
    keys = []
    for row in table.positions:
        key = compare_key(row.sets.get(sheet, ""))
        if key and key not in keys:
            keys.append(key)
    return keys


def _take_set(table, row, sheet, duty_set, result):
    row.sets[sheet] = table.add_set(sheet, duty_set).name
    if row.title not in result.added and row.title not in result.refilled:
        result.refilled.append(row.title)


def _refresh_sets(table, row, position, sources, result):
    """→ [(посада таблиці, аркуш, набір з "ЗАПОВНИТИ")] - чого немає в джерелах."""
    empty = []
    for sheet in SHEET_NAMES:
        current = table.set_for(sheet, row.sets.get(sheet, ""))
        if current is not None and not (current.is_to_fill and table.users(sheet, current) == [row]):
            continue
        fresh = prefill_set(position, sheet, sources)
        if fresh.is_to_fill:
            empty.append((row, sheet, fresh))
        else:
            _take_set(table, row, sheet, fresh, result)
    return empty


def _fill_by_analogy(table, row, sheet, to_fill_set, result):
    """Тексту в джерелах немає: набір схожої посади, а якщо й такої немає - "ЗАПОВНИТИ"."""
    ready = {}
    for other in table.positions:
        duty_set = table.set_for(sheet, other.sets.get(sheet, ""))
        if duty_set is not None and not duty_set.has_to_fill:
            ready[other.title] = duty_set
    similar = find_similar(row.title, ready)
    if similar:
        _take_set(table, row, sheet, similar_set(ready[similar], row.title, similar), result)
        result.by_analogy.append((sheet, row.title, similar))
    elif table.set_for(sheet, row.sets.get(sheet, "")) is None:
        _take_set(table, row, sheet, to_fill_set, result)


def _order_sets(table, used_before):
    """"Для всіх" → набори в порядку першого використання посадами → набори,
    якими ніхто ніколи не користувався (створені вручну). Набори, що були
    потрібні до оновлення, а тепер - ні, прибираються."""
    for sheet in SHEET_NAMES:
        sets = table.sets[sheet]
        ordered = {ALL_KEY: sets[ALL_KEY]} if ALL_KEY in sets else {}
        for key in _used_keys(table, sheet):
            if key in sets:
                ordered.setdefault(key, sets[key])
        for key, duty_set in sets.items():
            if key not in ordered and key not in used_before[sheet]:
                ordered[key] = duty_set
        table.sets[sheet] = ordered


def update_table(path, backup_path, positions, sources, remove_stale=False):
    """Синхронізує таблицю path зі штатом (positions); стара таблиця перед
    записом копіюється в backup_path."""
    created = not os.path.isfile(path)
    table = DutiesTable() if created else read_table(path, label_names(sources))
    result = UpdateResult(path, created=created, migrated=table.legacy)
    used_before = {sheet: set(_used_keys(table, sheet)) for sheet in SHEET_NAMES}
    for sheet in SHEET_NAMES:
        common = table.sets[sheet].get(ALL_KEY)
        if common is None or not common.items():
            table.sets[sheet][ALL_KEY] = common_set(sheet, sources)

    existing = {row.key: row for row in table.positions}
    staff_rows, empty = [], []
    for position in positions:
        row = existing.pop(position.key, None)
        if row is None:
            row = PositionRow(position.title)
            table.positions.append(row)
            result.added.append(position.title)
        row.title = position.title
        empty += _refresh_sets(table, row, position, sources, result)
        row.total = len(position.slots)
        row.vacant = len(position.slots) - position.occupied
        staff_rows.append(row)
    for row, sheet, to_fill_set in empty:
        _fill_by_analogy(table, row, sheet, to_fill_set, result)
    stale_rows = list(existing.values())
    (result.removed if remove_stale else result.stale_kept).extend(row.title for row in stale_rows)
    table.positions = staff_rows + ([] if remove_stale else stale_rows)
    _order_sets(table, used_before)

    for sheet in SHEET_NAMES:
        result.to_fill[sheet] = [row.title for row in staff_rows
                                 if (duty_set := table.set_for(sheet, row.sets.get(sheet, ""))) is None
                                 or duty_set.has_to_fill]
        result.set_counts[sheet] = len([key for key in table.sets[sheet] if key != ALL_KEY])
    if not created:
        shutil.copy2(path, backup_path)
    write_table(path, table)
    return result
