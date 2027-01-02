"""Різниця між книгами: «Функціональні» - робота за фахом, «Посадові» - вимоги
посади; обов'язки нової посади - за схожою посадою, а не копією Статуту."""
import pytest

from constants import SECTION_DUTIES, SECTION_GENERAL, SHEET_FUNCTIONAL, SHEET_JOB, TO_FILL
from content.book_difference import (
    difference_warnings, functional_wording, is_official, positions_with_same_duties, split_duties,
)
from content.duties_table import DutiesTable, DutySet, PositionRow
from content.similar_position import find_similar, similar_set
from duties_fixtures import make_positions


@pytest.mark.parametrize("text", [
    "Керівництво особовим складом групи;", "Керує роботою обслуги", "Контроль дисципліни;", "Ведення обліку майна;",
    "Забезпечення взаємодії з командуванням;", "Взаємодія з начальником групи;", "Участь у плануванні навчань;",
    "Участь у навчаннях з технічної підготовки;", "Дотримання правил безпеки.",
])
def test_official_duties_belong_to_the_job_book(text):
    assert is_official(text)


@pytest.mark.parametrize("text", [
    "Керування автомобілем;", "Технічне обслуговування машин;", "Контроль роботи обладнання;",
    "Участь у плануванні постачання;", "Забезпечення своєчасної доставки;", "Організація доставки майна;",
])
def test_work_by_specialty_belongs_to_the_functional_book(text):
    assert not is_official(text)


def test_split_keeps_every_duty_once_and_in_order():
    texts = ["Керівництво групою;", "Організація доставки;", "Контроль дисципліни;", "Контроль роботи складів."]
    functional, job = split_duties(texts)
    assert functional == ["Організація доставки;", "Контроль роботи складів."]
    assert job == ["Керівництво групою;", "Контроль дисципліни;"]


def test_functional_wording_changes_only_names_of_duties():
    assert functional_wording("При виконанні посадових обов’язків керується") == "При виконанні функціональних обов’язків керується"
    assert functional_wording("Посадові обов'язки і посадова особа") == "Функціональні обов'язки і посадова особа"
    assert functional_wording("службові обов’язки") == "службові обов’язки"


def _table(title, functional, job):
    table = DutiesTable()
    row = PositionRow(title)
    for sheet, texts in ((SHEET_FUNCTIONAL, functional), (SHEET_JOB, job)):
        duty_set = DutySet(title)
        for text in texts:
            duty_set.add(SECTION_DUTIES, text)
        row.sets[sheet] = table.add_set(sheet, duty_set).name
    table.positions.append(row)
    return table


@pytest.mark.parametrize("functional, job, reported", [
    (["а;", "б;"], ["а;", "б."], True),  # ті самі пункти, розділовий знак не важить
    (["а;", "б;", "в."], ["а;", "г."], True),  # половина коротшого списку
    (["а;", "б;", "в."], ["а;", "г;", "ґ."], False),
    (["а."], ["б."], False),
    ([TO_FILL], [TO_FILL], False),  # порожніми займається «ЗАПОВНИТИ»
])
def test_position_with_same_duties_in_both_books_is_reported(functional, job, reported):
    positions = make_positions()
    table = _table(positions[0].title, functional, job)
    assert positions_with_same_duties(table, positions) == ([positions[0].title] if reported else [])
    warnings = difference_warnings(table, positions)
    assert len(warnings) == reported
    if reported:
        assert warnings[0].startswith("Однакові обов'язки в обох книгах (1 посад)") and positions[0].title in warnings[0]


MEDIC = "Бойовий медик ремонтного взводу роти охорони"


@pytest.mark.parametrize("title, similar", [
    ("Бойовий медик автомобільного взводу роти охорони", MEDIC),
    ("Бойовий медик роти зв’язку", "Бойовий медик роти охорони"),  # той самий рівень підрозділу
    ("Бойовий медик окремої батареї", "Бойовий медик роти охорони"),  # батарея - та сама рота
    ("Старший бойовий медик роти зв’язку", None),  # інша посада
    ("Бойовий медик відділення зв’язку", None),  # такого відділення з медиком немає
    ("Бойовий медик медичного пункту", None),  # не бойовий підрозділ - робота своя
    ("Бойовий медик", None),
])
def test_similar_is_the_same_position_in_the_same_kind_of_unit(title, similar):
    assert find_similar(title, [MEDIC, "Бойовий медик роти охорони", "Водій роти зв’язку", "Бойовий медик штабу"]) == similar


def test_most_similar_title_wins():
    titles = ["Заступник командира роти охорони", "Заступник командира роти охорони з озброєння",
              "Заступник командира роти з навчання персоналу роти охорони"]
    assert find_similar("Заступник командира роти зв’язку з озброєння", titles) == titles[1]
    assert find_similar("Заступник командира роти з навчання персоналу роти зв’язку", titles) == titles[2]
    assert find_similar("Заступник командира роти зв’язку", titles) == titles[0]


def test_similar_set_is_rewritten_for_the_new_position():
    donor = DutySet("будь-яка назва")
    donor.add(SECTION_GENERAL, "Бойовий медик ремонтного взводу підпорядковується – Командиру ремонтного взводу роти охорони.")
    donor.add(SECTION_DUTIES, "Забезпечення взводу аптечками;", "Власне")
    title = "Бойовий медик взводу зв’язку роти підвозу"
    result = similar_set(donor, title, MEDIC)
    assert result.name == f"{title} (за аналогією)"
    assert result.texts() == {
        SECTION_GENERAL: ["Бойовий медик взводу зв’язку підпорядковується – Командиру взводу зв’язку роти підвозу."],
        SECTION_DUTIES: ["Забезпечення взводу аптечками;"],
    }
    assert {item.source for item in result.items()} == {f"За аналогією: {MEDIC} (перевірити)"}


def test_company_and_battery_are_renamed_into_each_other():
    donor = DutySet("x")
    donor.add(SECTION_DUTIES, "Взаємодія з командиром батареї;")
    donor.add(SECTION_DUTIES, "облік майна навчальної батареї.")
    result = similar_set(donor, "Старший технік роти охорони", "Старший технік навчальної батареї")
    assert [item.text for item in result.items()] == ["Взаємодія з командиром роти;", "облік майна роти охорони."]


def test_composite_title_keeps_bare_unit_words():
    """"Командир відділення – командир екіпажу …": слово "відділення" без назви не чіпається."""
    donor = DutySet("x")
    donor.add(SECTION_DUTIES, "Керівництво відділенням; навчання відділення підвозу пального.")
    result = similar_set(donor, "Командир відділення – командир екіпажу відділення охорони взводу",
                         "Командир відділення – командир екіпажу відділення підвозу взводу")
    assert result.items()[0].text == "Керівництво відділенням; навчання відділення охорони пального."
