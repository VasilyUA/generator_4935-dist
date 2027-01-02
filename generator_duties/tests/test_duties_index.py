"""Питання перед генерацією: чи оновити таблицю обов'язків, коли штат змінився, і рік книг;
що програма просить перевірити."""
from datetime import date

import pytest

import index
from constants import REVIEW_FILE_NAME, SECTION_DUTIES, SECTION_GENERAL, SHEET_FUNCTIONAL, SHEET_JOB
from content.duties_table import DutySet, read_table, write_table
from content.sources import Sources
from content.statute_reader import parse_statute_html
from duties_fixtures import ROSTER_ROWS, STATUTE_HTML, SUFFIX, make_positions
from generators.book_builder import BookReview, Signer
from generators.generate_books import BookResult
from generators.update_table import update_table

OLD, NEW = "Водій господарчого відділення", "Кухар господарчого відділення"
# Новий штат: посаду OLD перейменовано на NEW.
NEW_ROSTER = ROSTER_ROWS[:-1] + ((6, f"{NEW} {SUFFIX}", "1000005", "солдат", "ШОСТИЙ Шостий Шостий"),)


@pytest.fixture
def sources():
    return Sources(statute=parse_statute_html(STATUTE_HTML))


@pytest.fixture
def table_path(tmp_path, monkeypatch, sources):
    """Таблиця за попереднім штатом (ROSTER_ROWS)."""
    path, backup = tmp_path / "Обов'язки.xlsx", tmp_path / "Обов'язки (попередня).xlsx"
    monkeypatch.setattr(index, "DUTIES_FILE_NAME", str(path))
    monkeypatch.setattr(index, "DUTIES_BACKUP_FILE_NAME", str(backup))
    update_table(path, backup, make_positions(), sources)
    return path


def _answer(monkeypatch, value):
    """Відповідає на питання value. → поставлені питання: [(варіанти, типовий)]."""
    asked = []

    def ask(message, choices, default=None):
        asked.append(([answer for _, answer in choices], default))
        return value

    monkeypatch.setattr(index, "ask_choice", ask)
    return asked


def _titles(path):
    return [row.title for row in read_table(path).positions]


def test_nothing_is_asked_when_table_matches_staff(table_path, monkeypatch, sources):
    asked = _answer(monkeypatch, index.SYNC)
    assert index._offer_update(read_table(table_path), make_positions(), sources) is False
    assert asked == []


def test_default_answer_adds_new_positions_and_removes_nothing(table_path, monkeypatch, sources, capsys):
    asked = _answer(monkeypatch, index.ADD_NEW)
    positions = make_positions(NEW_ROSTER)
    assert index._offer_update(read_table(table_path), positions, sources) is True
    assert asked == [([index.ADD_NEW, index.SYNC, index.SKIP], index.ADD_NEW)]
    assert _titles(table_path) == [position.title for position in positions] + [OLD]
    out = capsys.readouterr().out
    assert f"- {NEW}" in out and f"- {OLD}" in out
    assert (table_path.parent / "Обов'язки (попередня).xlsx").exists()


def test_sync_also_removes_positions_absent_in_staff(table_path, monkeypatch, sources):
    _answer(monkeypatch, index.SYNC)
    positions = make_positions(NEW_ROSTER)
    assert index._offer_update(read_table(table_path), positions, sources) is True
    assert _titles(table_path) == [position.title for position in positions]
    assert index._offer_update(read_table(table_path), positions, sources) is False  # питати більше нема про що


def test_refusal_leaves_table_untouched(table_path, monkeypatch, sources):
    _answer(monkeypatch, index.SKIP)
    before = table_path.read_bytes()
    assert index._offer_update(read_table(table_path), make_positions(NEW_ROSTER), sources) is False
    assert table_path.read_bytes() == before


def test_choices_fit_the_difference(table_path, monkeypatch, sources):
    asked = _answer(monkeypatch, index.SKIP)
    table = read_table(table_path)
    index._offer_update(table, make_positions(ROSTER_ROWS + NEW_ROSTER[-1:]), sources)
    index._offer_update(table, make_positions(ROSTER_ROWS[:-1]), sources)
    # Лише нові - додати; лише зайві - прибрати, але типово нічого не видаляється.
    assert asked == [([index.ADD_NEW, index.SKIP], index.ADD_NEW), ([index.SYNC, index.SKIP], index.SKIP)]


@pytest.mark.parametrize("today, year", [
    (date(2026, 12, 31), 2027), (date(2027, 1, 1), 2027), (date(2027, 6, 30), 2027), (date(2027, 7, 1), 2028),
])
def test_default_year_is_current_until_july_then_next(today, year):
    assert index._default_year(today) == year


@pytest.fixture
def output(tmp_path, monkeypatch):
    """Порожня тека результату; на питання про рік - 2027."""
    path = tmp_path / "output"
    path.mkdir()
    monkeypatch.setattr(index, "OUTPUT_DIR", str(path))
    monkeypatch.setattr(index, "ask_text", lambda *args, **kwargs: "2027")
    return path


def _fake_books(monkeypatch):
    """Генерація без Word. → сюди потрапляють посади таблиці, з якої будувалися б книги."""
    titles = []

    def fake_books(positions, table, *args, **kwargs):
        titles.extend(row.title for row in table.positions)
        return [BookResult("книга.docx", "Посадові", BookReview())], Signer(name="Перший ПЕРШИЙ")

    monkeypatch.setattr(index, "generate_books", fake_books)
    return titles


def _set_duties(path, title, sheet, texts):
    """Дає посаді title власний набір з пунктами texts."""
    table = read_table(path)
    row = next(row for row in table.positions if row.title == title)
    duty_set = DutySet(f"{title} (власний)")
    duty_set.add(SECTION_GENERAL, "загальні положення")
    for text in texts:
        duty_set.add(SECTION_DUTIES, text)
    row.sets[sheet] = table.add_set(sheet, duty_set).name
    write_table(path, table)


def test_same_duties_in_both_books_get_into_the_review_file(table_path, output, monkeypatch, sources):
    _fake_books(monkeypatch)
    _set_duties(table_path, OLD, SHEET_FUNCTIONAL, ["перевозити майно;", "вести облік пального."])
    _set_duties(table_path, OLD, SHEET_JOB, ["вести облік пального;", "перевозити майно."])
    assert index._generate(make_positions(), sources, {}) == 0
    lines = (output / REVIEW_FILE_NAME).read_text(encoding="utf-8").splitlines()
    assert [line for line in lines if "Однакові обов'язки в обох книгах (1 посад)" in line and OLD in line]


def test_update_shows_which_duties_were_taken_by_analogy(table_path, sources, capsys):
    _set_duties(table_path, OLD, SHEET_FUNCTIONAL, ["перевозити майно відділення."])
    new = "Водій відділення підвозу"
    positions = make_positions(ROSTER_ROWS + ((7, f"{new} {SUFFIX}", "1000005", "солдат", ""),))
    index._update(positions, sources, remove=False, offer_to_open=False)
    out = capsys.readouterr().out
    assert "Обов'язки взято зі схожої посади - перевірте текст (1)" in out
    assert f"- [{SHEET_FUNCTIONAL}] {new} ← {OLD}" in out


def test_books_are_generated_from_updated_table(table_path, output, monkeypatch, sources):
    _answer(monkeypatch, index.SYNC)
    titles = _fake_books(monkeypatch)
    positions = make_positions(NEW_ROSTER)
    assert index._generate(positions, sources, {}) == 0
    assert titles == [position.title for position in positions]
    assert list(output.iterdir()) == []  # перевіряти вручну нічого - файлу немає
