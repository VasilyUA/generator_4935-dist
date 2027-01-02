import openpyxl
import pytest

from constants import ALL_POSITIONS, SECTION_DUTIES, SHEET_FUNCTIONAL, SHEET_JOB, SHEET_POSITIONS, TO_FILL
from content.duties_table import DutySet, PositionRow, read_table, write_table
from content.sample_reader import read_sample
from content.sources import Sources
from content.statute_reader import parse_statute_html
from duties_fixtures import STATUTE_HTML, SUFFIX, make_positions, write_sample
from generators.update_table import positions_without_set, stale_positions, stale_sets, update_table

SOLDIER = "Загальні обов’язки військовослужбовців рядового складу (Статут)"


@pytest.fixture
def sources(tmp_path):
    return Sources(statute=parse_statute_html(STATUTE_HTML), sample=read_sample(write_sample(tmp_path / "s.docx")))


def _rows_with_gunner():
    from duties_fixtures import ROSTER_ROWS
    return ROSTER_ROWS + ((7, f"Кулеметник 2 відділення 3 взводу {SUFFIX}", "1000006", "солдат", ""),)


def test_first_run_creates_positions_and_shared_sets(tmp_path, sources):
    path, backup = tmp_path / "t.xlsx", tmp_path / "b.xlsx"
    positions = make_positions(_rows_with_gunner())
    result = update_table(path, backup, positions, sources)
    assert result.created and not result.migrated and not backup.exists()
    assert result.added == [p.title for p in positions]
    table = read_table(path)
    assert [row.title for row in table.positions] == [p.title for p in positions]
    rifleman, gunner = table.positions[3], table.positions[5]
    assert rifleman.sets[SHEET_JOB] == gunner.sets[SHEET_JOB] == SOLDIER
    # Функціональні обов'язки в кожного свої: чого немає в зразку - "ЗАПОВНИТИ", а не текст Статуту.
    assert (rifleman.sets[SHEET_FUNCTIONAL], gunner.sets[SHEET_FUNCTIONAL]) == (rifleman.title, gunner.title)
    counts = [cell.value for cell in openpyxl.load_workbook(path)[SHEET_POSITIONS][5][3:5]]
    assert counts == [2, 1]
    names = list(table.sets[SHEET_JOB])
    assert names[0] == "для всіх"
    assert len([key for key in names if key == SOLDIER.lower()]) == 1
    assert result.to_fill == {SHEET_FUNCTIONAL: [p.title for p in positions[1:]], SHEET_JOB: []}
    assert result.set_counts[SHEET_JOB] == len(table.sets[SHEET_JOB]) - 1


def test_second_run_keeps_user_edits_and_backs_up(tmp_path, sources):
    path, backup = tmp_path / "t.xlsx", tmp_path / "b.xlsx"
    positions = make_positions()
    update_table(path, backup, positions, sources)
    table = read_table(path)
    soldier = table.set_for(SHEET_JOB, SOLDIER)
    soldier.sections[SECTION_DUTIES][0].text = "мій текст"
    write_table(path, table)
    result = update_table(path, backup, positions, sources)
    assert not result.created and backup.exists()
    assert result.added == [] and result.refilled == []
    assert read_table(path).set_for(SHEET_JOB, SOLDIER).sections[SECTION_DUTIES][0].text == "мій текст"


def test_to_fill_sets_are_refilled_when_sources_appear(tmp_path, sources):
    path, backup = tmp_path / "t.xlsx", tmp_path / "b.xlsx"
    positions = make_positions()
    result = update_table(path, backup, positions, Sources())
    assert result.to_fill[SHEET_JOB] == [p.title for p in positions]
    assert len(read_table(path).sets[SHEET_JOB]) == len(positions) + 1
    result = update_table(path, backup, positions, sources)
    assert result.refilled == [p.title for p in positions]
    assert result.to_fill[SHEET_JOB] == []
    table = read_table(path)
    assert all(not duty_set.is_to_fill for duty_set in table.sets[SHEET_JOB].values())
    assert table.set_for(SHEET_JOB, ALL_POSITIONS).items()


def test_to_fill_sets_stay_when_sources_still_have_nothing(tmp_path):
    path, backup = tmp_path / "t.xlsx", tmp_path / "b.xlsx"
    positions = make_positions()
    update_table(path, backup, positions, Sources())
    result = update_table(path, backup, positions, Sources())
    assert result.refilled == []


def test_missing_set_reference_is_filled_again(tmp_path, sources):
    path, backup = tmp_path / "t.xlsx", tmp_path / "b.xlsx"
    positions = make_positions()
    update_table(path, backup, positions, sources)
    table = read_table(path)
    table.positions[0].sets[SHEET_JOB] = "Набір, якого немає"
    table.positions[1].sets[SHEET_JOB] = ""
    write_table(path, table)
    result = update_table(path, backup, positions, sources)
    table = read_table(path)
    assert table.positions[0].sets[SHEET_JOB] == "Командир батальйону (Статут)"
    assert table.positions[1].sets[SHEET_JOB] == "Начальник штабу батальйону (Статут)"
    # Заміну видно користувачу: у назві набору могла бути описка.
    assert result.added == [] and result.refilled == [positions[0].title, positions[1].title]


def test_shared_to_fill_set_is_not_refilled_for_one_position(tmp_path, sources):
    path, backup = tmp_path / "t.xlsx", tmp_path / "b.xlsx"
    positions = make_positions()
    update_table(path, backup, positions, sources)
    table = read_table(path)
    shared = table.add_set(SHEET_JOB, DutySet("Спільний"))
    shared.add(SECTION_DUTIES, TO_FILL, TO_FILL)
    table.positions[0].sets[SHEET_JOB] = table.positions[1].sets[SHEET_JOB] = "Спільний"
    write_table(path, table)
    result = update_table(path, backup, positions, sources)
    assert result.refilled == []
    assert read_table(path).positions[0].sets[SHEET_JOB] == "Спільний"


def test_stale_positions_are_removed_only_when_confirmed_with_their_sets(tmp_path, sources):
    path, backup = tmp_path / "t.xlsx", tmp_path / "b.xlsx"
    positions = make_positions()
    update_table(path, backup, positions, sources)
    table = read_table(path)
    table.add_set(SHEET_JOB, DutySet("Створений вручну"))
    write_table(path, table)
    driver_set = table.positions[-1].sets[SHEET_JOB]
    fewer = positions[:-1]
    assert stale_positions(read_table(path), fewer) == [positions[-1].title]
    result = update_table(path, backup, fewer, sources, remove_stale=False)
    assert result.stale_kept == [positions[-1].title]
    assert read_table(path).positions[-1].title == positions[-1].title
    result = update_table(path, backup, fewer, sources, remove_stale=True)
    assert result.removed == [positions[-1].title]
    table = read_table(path)
    assert positions[-1].title not in [row.title for row in table.positions]
    assert table.set_for(SHEET_JOB, "Створений вручну") is not None
    # Набір солдата потрібен іншим посадам - лишається.
    assert table.set_for(SHEET_JOB, driver_set) is not None


def test_set_used_only_by_removed_position_disappears(tmp_path, sources):
    path, backup = tmp_path / "t.xlsx", tmp_path / "b.xlsx"
    positions = make_positions()
    update_table(path, backup, positions, sources)
    table = read_table(path)
    commander_sets = table.positions[0].sets
    # Про це попереджає питання перед видаленням; спільні набори (напр. солдата) не зникають.
    assert stale_sets(table, positions[1:]) == [f"{name} ({sheet})" for sheet, name in commander_sets.items()]
    driver_functional = f"{positions[-1].title} ({SHEET_FUNCTIONAL})"
    assert stale_sets(table, positions) == []
    assert stale_sets(table, positions[:-1]) == [driver_functional]
    table.positions[-1].sets[SHEET_JOB] = ALL_POSITIONS  # «Для всіх» лишається завжди
    assert stale_sets(table, positions[:-1]) == [driver_functional]
    update_table(path, backup, positions[1:], sources, remove_stale=True)
    table = read_table(path)
    assert all(table.set_for(sheet, name) is None for sheet, name in commander_sets.items())


def test_positions_without_set_are_new_ones_and_those_with_empty_cell(tmp_path, sources):
    path = tmp_path / "t.xlsx"
    positions = make_positions()
    update_table(path, tmp_path / "b.xlsx", positions[:-1], sources)
    table = read_table(path)
    assert positions_without_set(table, positions[:-1]) == []
    assert positions_without_set(table, positions) == [positions[-1].title]
    table.positions[0].sets[SHEET_JOB] = ""
    # Назва набору, якого немає, - радше описка: про неї каже файл перевірки, а не питання про оновлення.
    table.positions[1].sets[SHEET_JOB] = "Набір, якого немає"
    assert positions_without_set(table, positions[:-1]) == [positions[0].title]


def test_existing_common_set_is_kept(tmp_path, sources):
    path, backup = tmp_path / "t.xlsx", tmp_path / "b.xlsx"
    common = DutySet(ALL_POSITIONS)
    common.add(SECTION_DUTIES, "спільний пункт")
    from content.duties_table import DutiesTable
    table = DutiesTable()
    table.add_set(SHEET_JOB, common)
    write_table(path, table)
    update_table(path, backup, make_positions(), sources)
    assert read_table(path).set_for(SHEET_JOB, ALL_POSITIONS).texts() == {SECTION_DUTIES: ["спільний пункт"]}


def test_legacy_table_is_migrated_and_renamed_titles_are_matched(tmp_path, sources):
    path, backup = tmp_path / "t.xlsx", tmp_path / "b.xlsx"
    positions = make_positions()
    workbook = openpyxl.Workbook()
    ws = workbook.active
    ws.title = SHEET_JOB
    ws.append(["Посада", "Розділ", "Текст", "Джерело"])
    ws.append(["Начальник штабу-заступник командира батальйону", "Обов'язки", TO_FILL, TO_FILL])
    ws.append(["Стрілець відділення взводу", "Обов'язки", "власний пункт", ""])
    workbook.save(path)
    result = update_table(path, backup, positions, sources)
    assert result.migrated
    table = read_table(path)
    assert SHEET_POSITIONS in openpyxl.load_workbook(path).sheetnames
    chief = table.position(positions[1].key)
    assert chief.title == positions[1].title
    assert chief.sets[SHEET_JOB] == "Начальник штабу батальйону (Статут)"
    assert positions[1].title in result.refilled
    rifleman = table.position(positions[3].key)
    assert table.set_for(SHEET_JOB, rifleman.sets[SHEET_JOB]).texts() == {SECTION_DUTIES: ["власний пункт"]}


def test_existing_row_keeps_set_and_new_position_is_added(tmp_path, sources):
    path, backup = tmp_path / "t.xlsx", tmp_path / "b.xlsx"
    positions = make_positions()
    update_table(path, backup, positions[:2], sources)
    table = read_table(path)
    assert [row.title for row in table.positions] == [p.title for p in positions[:2]]
    result = update_table(path, backup, positions, sources)
    assert result.added == [p.title for p in positions[2:]]
    assert isinstance(read_table(path).positions[0], PositionRow)


def _rows(*titles):
    return [(number, f"{title} {SUFFIX}", "1000009", "солдат", "") for number, title in enumerate(titles, start=1)]


def _fill_functional(path, title, text):
    table = read_table(path)
    row = next(row for row in table.positions if row.title == title)
    duty_set = DutySet(f"{title} (власні)")
    duty_set.add(SECTION_DUTIES, text)
    row.sets[SHEET_FUNCTIONAL] = table.add_set(SHEET_FUNCTIONAL, duty_set).name
    table.sets[SHEET_FUNCTIONAL].pop(title.lower(), None)
    write_table(path, table)


def test_new_position_gets_duties_of_a_similar_one(tmp_path, sources):
    path, backup = tmp_path / "t.xlsx", tmp_path / "b.xlsx"
    old, new = "Кулеметник відділення охорони роти охорони", "Кулеметник відділення підвозу роти зв’язку"
    update_table(path, backup, make_positions(_rows(old)), sources)
    _fill_functional(path, old, "вести вогонь з позицій відділення охорони;")
    result = update_table(path, backup, make_positions(_rows(old, new, "Писар штабу")), sources)
    assert result.added == [new, "Писар штабу"] and result.refilled == []
    assert result.by_analogy == [(SHEET_FUNCTIONAL, new, old)]
    assert result.to_fill == {SHEET_FUNCTIONAL: ["Писар штабу"], SHEET_JOB: []}
    table = read_table(path)
    row = table.positions[1]
    assert row.sets == {SHEET_FUNCTIONAL: f"{new} (за аналогією)", SHEET_JOB: SOLDIER}
    item = table.set_for(SHEET_FUNCTIONAL, row.sets[SHEET_FUNCTIONAL]).items()[0]
    assert (item.text, item.source) == ("вести вогонь з позицій відділення підвозу;", f"За аналогією: {old} (перевірити)")
    assert table.set_for(SHEET_FUNCTIONAL, new) is None  # зайвого набору з «ЗАПОВНИТИ» не лишилось


def test_to_fill_set_is_replaced_when_similar_position_gets_text(tmp_path, sources):
    path, backup = tmp_path / "t.xlsx", tmp_path / "b.xlsx"
    first, second = "Кулеметник роти охорони", "Кулеметник роти зв’язку"
    positions = make_positions(_rows(first, second))
    assert update_table(path, backup, positions, sources).by_analogy == []
    _fill_functional(path, first, "обслуговувати кулемет;")
    result = update_table(path, backup, positions, sources)
    assert result.refilled == [second] and result.by_analogy == [(SHEET_FUNCTIONAL, second, first)]
    assert result.to_fill[SHEET_FUNCTIONAL] == []
    assert update_table(path, backup, positions, sources).by_analogy == []  # наступного разу вже нічого підбирати
