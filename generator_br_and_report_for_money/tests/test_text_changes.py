import sys
from pathlib import Path

import pytest

sys.path.append(str(Path(__file__).resolve().parent.parent))

from checker_log_war.text_changes import (
    ADD, LETTERS, ORDER, RANK, REMOVE, SIGNS, TEXT, changes_between, context_sides, normalize, shown, words,
)

# Вигадані люди й позиції - справжніх ПІБ і назв у тестах немає.
FIRST, SECOND, THIRD = ("солдат ПЕРШИЙ Перший Першович", "сержант ДРУГИЙ Другий Другович",
                        "старший матрос ТРЕТІЙ Третій Третьович")


def _summary(old, new):
    """Зміни коротко: для слів - що на що, для людей - самі люди."""
    result = []
    for change in changes_between(old, new):
        sides = change.old, change.new
        if change.kind == TEXT:
            sides = tuple("".join(text for text, changed in side if changed) for side in context_sides([sides], 0))
        elif change.kind in (REMOVE, ADD, ORDER):
            sides = tuple([person for person, _after in side] for side in sides)
        result.append((change.kind, *sides))
    return result


def test_other_spelling_of_the_same_text_is_not_a_change():
    old = "РОП «ПЕРША»  –  оборона П’ЯТОЇ роти\u00a0…"
    new = 'РОП "ПЕРША" - оборона П\'ЯТОЇ\u200b роти ...'
    assert changes_between(old, new) == []
    assert shown(old) == "РОП «ПЕРША» – оборона П’ЯТОЇ роти ..."
    assert len(normalize(old)) == len(shown(old))   # місце слова в обох текстах те саме


def test_close_changes_are_one_change_and_far_ones_are_separate():
    assert _summary("ВОП «ДРУГА» та ВП «ТРЕТЯ» тримати", "ВОП «П'ЯТА» та ВП «ШОСТА» тримати") == [
        (TEXT, "«ДРУГА» та ВП «ТРЕТЯ»", "«П'ЯТА» та ВП «ШОСТА»")]
    assert _summary("ДРУГА рота тримати рубіж до ранку ТРЕТЯ", "П'ЯТА рота тримати рубіж до ранку ШОСТА") == [
        (TEXT, "ДРУГА", "П'ЯТА"), (TEXT, "ТРЕТЯ", "ШОСТА")]


def test_repeated_change_is_counted_once():
    [change] = changes_between("ХАБ «ПЕРШИЙ» та ХАБ «ДРУГИЙ», силами чергових змін; знову ХАБ «ПЕРШИЙ» та ХАБ «ДРУГИЙ»",
                               "ХАБ «ПЕРШИЙ» та «ДРУГИЙ», силами чергових змін; знову ХАБ «ПЕРШИЙ» та «ДРУГИЙ»")
    assert (change.kind, change.count) == (TEXT, 2)
    old, new = context_sides([(change.old, change.new), *change.more], 2)
    assert "".join(text for text, _changed in old) == "... «ПЕРШИЙ» та ХАБ «ДРУГИЙ», силами ... «ПЕРШИЙ» та ХАБ «ДРУГИЙ»"
    assert [text for text, changed in old if changed] == ["ХАБ", "ХАБ"]
    assert not any(changed for _text, changed in new)


def test_changed_phrase_is_marked_whole_with_words_around():
    [change] = changes_between("один два три чотири п'ять РОП «ПЕРША», ПВ «ДРУГА» шість сім вісім дев'ять десять",
                               "один два три чотири п'ять РОП «ТРЕТЯ», ПВ «П'ЯТА» шість сім вісім дев'ять десять")
    old, _new = context_sides([(change.old, change.new)], 3)
    assert old == [("... ", False), ("чотири п'ять РОП ", False), ("«ПЕРША», ПВ «ДРУГА»", True),
                   (" шість сім вісім", False), ("\u00a0...", False)]


@pytest.mark.parametrize("old, new", [
    ("ПВ «ПЕРША» [та «ДРУГА»], ВП «П'ЯТА»", "ПВ «ПЕРША»[, «ДРУГА» та «ТРЕТЯ»], ВП «П'ЯТА»"),
    ("до зміни обстановки [здійснила] облаштування укриттів", "до зміни обстановки[, здійснювала] облаштування укриттів"),
    ("противника[, управління, щодо ведення] коригування вогню", "противника[; здійснювала управління,] коригування вогню"),
    ("ХАБ «ПЕРШИЙ» та [ХАБ] «ДРУГИЙ» і далі", "ХАБ «ПЕРШИЙ» та «ДРУГИЙ» і далі"),
    ("один[;] два три чотири", "один[, інше] два три чотири"),
    ("один[, інше,] два три чотири", "один два три чотири"),
    ("рота вела бій", "рота вела бій [та розвідку.]"),
])
def test_signs_near_changed_words_are_marked_with_them(old, new):
    """Замінити червоне на зелене має бути досить - і кома біля зміненого слова теж."""
    plain = [text.replace("[", "").replace("]", "") for text in (old, new)]
    changes = changes_between(*plain)
    assert {change.kind for change in changes} == {TEXT}
    sides = context_sides([place for change in changes for place in [(change.old, change.new), *change.more]], 9)
    assert ["".join(f"[{text}]" if changed else text for text, changed in side) for side in sides] == [old, new]


def test_signs_at_the_beginning_and_around_brackets_are_not_lost():
    assert _summary("- Командиру 1 роти", "Командиру 1 роти") == [(SIGNS, "- Командиру", "Командиру")]
    assert _summary("рота (без техніки) вела бій", "рота без техніки вела бій") == [
        (SIGNS, "рота (без", "рота без"), (SIGNS, "техніки) вела", "техніки вела")]


def test_person_is_one_word():
    """Прізвища схожі, та це різні люди: прибрати одну й дописати другу цілком."""
    other = "солдат ПЕРШИЙ Інший Першович"
    assert _summary(f"залучити: {FIRST}, {SECOND};", f"залучити: {SECOND}, {other};")[:2] == [
        (REMOVE, [FIRST], []), (ADD, [], [other])]


def test_added_people_say_after_whom_to_write_them():
    [change] = [change for change in changes_between(f"залучити: {FIRST};", f"залучити: {FIRST}, {SECOND}, {THIRD};")
                if change.kind == ADD]
    assert change.new == [(SECOND, FIRST), (THIRD, SECOND)]


def test_other_place_in_the_list_is_order():
    assert _summary(f"{FIRST}, {SECOND}, {THIRD}", f"{THIRD}, {FIRST}, {SECOND}") == [(ORDER, [THIRD], [THIRD])]


@pytest.mark.parametrize("old, new", [
    ("молодший сержант", "сержант"), ("рядовий", "матрос"), ("капітан 3 рангу", "капітан 2 рангу"),
    ("Старший сержант", "головний сержант"), ("", "солдат"),
])
def test_other_rank_of_the_same_person(old, new):
    name = "ДЕСЯТИЙ Десятий Десятович"
    assert _summary(f"залучити: {FIRST}, {old} {name}", f"залучити: {FIRST}, {new} {name}") == [
        (RANK, [(old or "без звання", name)], [(new, name)])]


def test_person_with_surname_in_small_letters_is_the_same_person():
    assert _summary("Солдат Перший Перший Першович", FIRST) == [(LETTERS, "Солдат Перший Перший Першович", FIRST)]
    assert [word.person for word in words("старший стрілець Перша Олена Іванівна тримала рубіж")] == [
        False, False, True, False, False]


def test_letters_and_signs_are_separate_small_changes():
    changes = changes_between(f"ВОП: «Перша»; {FIRST}, {SECOND}, {THIRD}", f"ВОП «ПЕРША»; {FIRST}; {SECOND}; {THIRD}.")
    assert [(change.kind, change.old, change.new, change.count) for change in changes] == [
        (LETTERS, "«Перша»", "«ПЕРША»", 1),
        (SIGNS, "ВОП: «Перша»", "ВОП «ПЕРША»", 1), (SIGNS, "Першович,", "Першович;", 2), (SIGNS, "Третьович", "Третьович.", 1)]


def test_key_is_the_same_for_the_same_change_in_another_paragraph():
    [first] = changes_between("1 рота обороняє РОП «ПЕРША» силами роти", "1 рота обороняє РОП «ДРУГА» силами роти")
    [second] = changes_between("2 рота, зокрема РОП «Перша».", "2 рота, зокрема РОП «Друга».")
    assert first.key == second.key
    [other] = changes_between("2 рота, зокрема РОП «Перша».", "2 рота, зокрема РОП «Третя».")
    assert other.key != first.key
