from datetime import date

import pytest

import utils.prompts as prompts
from utils.prompts import ask_date, ask_yes_no


def _patch_prompt(monkeypatch, name, init, execute):
    """Підміняє ListPrompt чи InputPrompt саме в utils.prompts окремим
    класом, а не атрибути класів InquirerPy: у спільному прогоні всіх
    проєктів conftest.py інших проєктів ставлять на місце ОБОХ класів
    InquirerPy один і той самий клас-заглушку - патч одного тоді
    переписував і другий. Справжній __init__ ще й торкається консолі
    (NoConsoleScreenBufferError під Git Bash), тож його теж підмінено."""
    monkeypatch.setattr(prompts, name, type(name, (), {"__init__": init, "execute": execute}))


def _stub_init(self, message, choices, default):
    pass


def test_ask_yes_no_returns_execute_result(monkeypatch):
    _patch_prompt(monkeypatch, "ListPrompt", _stub_init, lambda self: True)

    assert ask_yes_no("Відкрити файл?", default=True) is True


def test_ask_yes_no_returns_false_when_declined(monkeypatch):
    _patch_prompt(monkeypatch, "ListPrompt", _stub_init, lambda self: False)

    assert ask_yes_no("Відкрити файл?", default=True) is False


def test_ask_yes_no_passes_message_and_default_to_the_prompt(monkeypatch):
    captured = {}

    def _capture_init(self, message, choices, default):
        captured["message"] = message
        captured["default"] = default
        captured["choice_values"] = [choice["value"] for choice in choices]

    _patch_prompt(monkeypatch, "ListPrompt", _capture_init, lambda self: True)

    ask_yes_no("Відкрити output/ОБЛІК.xlsx?", default=False)

    assert captured["message"] == "Відкрити output/ОБЛІК.xlsx?"
    assert captured["default"] is False
    assert captured["choice_values"] == [False, True]


def _stub_input_init(self, message, default, validate, invalid_message):
    pass


def test_ask_date_returns_the_parsed_date(monkeypatch):
    _patch_prompt(monkeypatch, "InputPrompt", _stub_input_init, lambda self: "01.10.2026")

    assert ask_date("Оберіть дату", default=date(2026, 10, 6)) == date(2026, 10, 1)


def test_ask_date_passes_the_message_and_the_default_as_dd_mm_yyyy_text(monkeypatch):
    captured = {}

    def _capture_init(self, message, default, validate, invalid_message):
        captured["message"] = message
        captured["default"] = default

    _patch_prompt(monkeypatch, "InputPrompt", _capture_init, lambda self: "06.10.2026")

    ask_date("Оберіть дату, за яку вивантажити файли", default=date(2026, 10, 6))

    assert captured["message"] == "Оберіть дату, за яку вивантажити файли"
    assert captured["default"] == "06.10.2026"


@pytest.mark.parametrize("text, expected", [
    ("01.10.2026", True),
    ("2026.10.01", False),  # не той порядок
    ("31.02.2026", False),  # невалідна дата (лютий не має 31 дня)
    ("", False),
    (None, False),
])
def test_is_valid_date_text(text, expected):
    assert prompts._is_valid_date_text(text) is expected


_TODAY = date(2026, 12, 1)


def _choose(monkeypatch, picked):
    """ask_recent_date, де користувач обрав picked (значення пункту чи
    функція від пунктів). Повертає (результат, що побачив користувач)."""
    seen = {}

    def _capture_init(self, message, choices, default):
        seen.update(message=message, names=[choice["name"] for choice in choices], default=default)
        seen["values"] = [choice["value"] for choice in choices]

    _patch_prompt(monkeypatch, "ListPrompt", _capture_init, lambda self: picked(seen["values"]))
    return prompts.ask_recent_date("Оберіть дату отримання файлів", today=_TODAY), seen


def test_recent_date_offers_yesterday_today_and_choosing_a_date(monkeypatch):
    """Рішення користувача: три варіанти - учорашня дата, сьогоднішня й
    "Обрати дату"; типово (Enter) - сьогоднішня, як і раніше."""
    result, seen = _choose(monkeypatch, lambda values: values[0])

    assert result == date(2026, 11, 30)
    assert seen["message"] == "Оберіть дату отримання файлів"
    assert seen["names"] == ["Вчорашня дата (30.11.2026)", "Сьогоднішня дата (01.12.2026)", "Обрати дату"]
    assert seen["default"] == _TODAY
    assert _choose(monkeypatch, lambda values: values[1])[0] == _TODAY


def test_choosing_a_date_opens_the_date_field_with_the_same_question(monkeypatch):
    """"Обрати дату" - те саме поле дд.мм.рррр, що й раніше (Enter - сьогодні)."""
    captured = {}

    def _capture_input(self, message, default, validate, invalid_message):
        captured.update(message=message, default=default)

    _patch_prompt(monkeypatch, "InputPrompt", _capture_input, lambda self: "25.11.2026")

    result, _seen = _choose(monkeypatch, lambda values: values[2])

    assert result == date(2026, 11, 25)
    assert captured == {"message": "Оберіть дату отримання файлів", "default": "01.12.2026"}


def test_ask_checked_shows_plain_strings_as_group_headings(monkeypatch):
    """Заголовок групи - не галочка: курсор на нього не стає."""
    captured = {}
    _patch_prompt(monkeypatch, "_Checklist", lambda self, **kwargs: captured.update(kwargs), lambda self: ["book61"])

    assert prompts.ask_checked("Що зробити?", ["Книги:", ("book61", "book61", True), ("ЦВС", "cvs", False)]) == ["book61"]

    heading, *ticks = captured["choices"]
    assert isinstance(heading, prompts.Separator) and str(heading) == "Книги:"
    assert ticks == [{"name": "book61", "value": "book61", "enabled": True}, {"name": "ЦВС", "value": "cvs", "enabled": False}]


def _group(*enabled):
    """Рядок "усі книги", дві книги й галочка поза групою."""
    values = (("усі книги", ("book61", "cvs")), ("book61", "book61"), ("ЦВС", "cvs"), ("файли БЧС", "bchs"))
    return [{"name": name, "value": value, "enabled": on} for (name, value), on in zip(values, enabled, strict=True)]


@pytest.mark.parametrize("before, row, after", [
    ((False, False, True, False), 0, (True, True, True, False)),  # "усі книги" - позначити всі
    ((True, True, True, True), 0, (False, False, False, True)),  # ще раз - зняти всі, решту не чіпати
    ((True, True, True, False), 2, (False, True, False, False)),  # знято одну книгу - "усі" теж
    ((False, True, False, False), 2, (True, True, True, False)),  # позначено останню - "усі" теж
    ((False, False, False, False), 3, (False, False, False, True)),
])
def test_row_for_the_whole_group_and_its_ticks_follow_each_other(before, row, after):
    """Запитання користувача 28.12.2026: чи можна вибрати всі книги одразу."""
    choices = _group(*before)

    prompts._toggle(choices, choices[row])

    assert tuple(choice["enabled"] for choice in choices) == after


def test_row_for_the_whole_group_is_not_an_answer(monkeypatch):
    captured = {}
    group = ("book61", "cvs")
    _patch_prompt(monkeypatch, "_Checklist", lambda self, **kwargs: captured.update(kwargs),
                  lambda self: [group, "book61", "cvs"])

    assert prompts.ask_checked("Що?", [("усі книги", group), ("book61", "book61", True), ("ЦВС", "cvs", True),
                                       ("файли БЧС", "bchs", False)]) == ["book61", "cvs"]

    assert captured["choices"][0] == {"name": "усі книги", "value": group, "enabled": True}  # усі вже позначено
    shown = captured["transformer"]
    assert shown(["усі книги", "book61", "ЦВС", "файли БЧС"]) == "усі книги, файли БЧС"
    assert shown(["book61", "файли БЧС"]) == "book61, файли БЧС" and shown([]) == "нічого"
