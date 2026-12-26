"""Варіанти абзаців ЩОДЕННА і ЗАВДАННЯ, обрані в терміналі (content/text_variants.py,
user_input.py::_ask_text_variants) - на вигаданих текстах."""
import sys
from datetime import datetime
from pathlib import Path

sys.path.append(str(Path(__file__).resolve().parent.parent))

from docx import Document

import content.text_variants as tv
import generators.generate_documents_br_every_day as daily_br_module
import generators.generate_documents_br_weekly_task as weekly_task_module
import generators.generate_documents_combat_log_extract_war_every_week as weekly_extract_module
import generators.generate_extract_log_war_general_br_every_day as daily_extract_module
import process_generate_br as process_module
import user_input

_BASE = {"підрозділ1": "Перший абзац {battalion}.", "підрозділ2": "Другий абзац."}
_BASE_EXTRACT = {"підрозділ1": "Перший абзац виконано.", "підрозділ2": "Другий абзац виконано."}
# Варіант 2 - лише для Підрозділу 1 (Підрозділу 2 - абзац варіанта 1), варіант 3 - порожній.
_VARIANTS = {1: _BASE, 2: {"підрозділ1": "Перший абзац, варіант 2 {battalion}."}, 3: {}}
_EXTRACT_VARIANTS = {1: _BASE_EXTRACT, 2: {"підрозділ1": "Перший абзац, варіант 2, виконано."}, 3: {}}


def _install_daily(monkeypatch):
    monkeypatch.setattr(tv, "PARAGRAPH_MAP_VARIANTS", _VARIANTS)
    monkeypatch.setattr(tv, "PARAGRAPH_MAP_FOR_EXTRACT_VARIANTS", _EXTRACT_VARIANTS)


# --- content/text_variants.py ---------------------------------------------------


def test_daily_variant_numbers_lists_only_filled_variants():
    assert tv.daily_variant_numbers(_VARIANTS) == [1, 2]
    assert tv.weekly_variant_numbers([[("Підрозділ 1", "Текст")], [], [("Підрозділ 1", "Інший")]]) == [1, 3]


def test_daily_paragraphs_take_chosen_variant_and_fall_back_to_variant_1(monkeypatch):
    _install_daily(monkeypatch)

    assert tv.daily_paragraphs(_BASE) == _BASE
    with tv.text_variants_in_use(daily=2):
        assert tv.daily_paragraphs(_BASE) == {"підрозділ1": "Перший абзац, варіант 2 {battalion}.", "підрозділ2": "Другий абзац."}
        assert tv.daily_extract_paragraphs(_BASE_EXTRACT)["підрозділ1"] == "Перший абзац, варіант 2, виконано."
        assert tv.daily_fallbacks() == ["підрозділ2"]
        assert tv.chosen_daily_variant() == 2
    # Після генерації - знову варіант 1.
    assert tv.chosen_daily_variant() == 1
    assert tv.daily_fallbacks() == []


def test_weekly_variant_index_is_rotation_or_chosen_variant():
    assert tv.weekly_variant_index(2) == 2
    with tv.text_variants_in_use(weekly=tv.ROTATION):
        assert tv.weekly_variant_index(1) == 1
    with tv.text_variants_in_use(weekly=3):
        assert tv.weekly_variant_index(0) == 2
        assert tv.weekly_variant_index(1) == 2
    assert tv.weekly_variant_index(0) == 0


# --- питання в терміналі ----------------------------------------------------------


class _Prompts:
    """Підміна ListPrompt: запам'ятовує питання, відповідає з черги."""

    def __init__(self, answers):
        self.answers, self.asked = list(answers), []

    def __call__(self, **kwargs):
        self.asked.append(kwargs)
        prompts = self

        class _Prompt:
            def execute(self):
                return prompts.answers.pop(0)
        return _Prompt()


def test_text_variants_are_asked_only_when_there_is_a_choice(monkeypatch):
    prompts = _Prompts([])
    monkeypatch.setattr(user_input, "ListPrompt", prompts)
    monkeypatch.setattr(user_input, "daily_variant_numbers", lambda: [1])
    monkeypatch.setattr(user_input, "weekly_variant_numbers", lambda: [1])

    assert user_input._ask_text_variants(user_input.RUN_MODE_ALL) == (1, tv.ROTATION)
    assert prompts.asked == []


def test_text_variants_are_not_asked_without_br(monkeypatch):
    prompts = _Prompts([])
    monkeypatch.setattr(user_input, "ListPrompt", prompts)
    monkeypatch.setattr(user_input, "daily_variant_numbers", lambda: [1, 2, 3])
    monkeypatch.setattr(user_input, "weekly_variant_numbers", lambda: [1, 2, 3])

    assert user_input._ask_text_variants(user_input.RUN_MODE_REPORT_ONLY) == (1, tv.ROTATION)
    assert prompts.asked == []


def test_text_variants_ask_daily_and_weekly_variant(monkeypatch):
    prompts = _Prompts([3, 2])
    monkeypatch.setattr(user_input, "ListPrompt", prompts)
    monkeypatch.setattr(user_input, "daily_variant_numbers", lambda: [1, 2, 3])
    monkeypatch.setattr(user_input, "weekly_variant_numbers", lambda: [1, 2, 3])

    assert user_input._ask_text_variants(user_input.RUN_MODE_BR_ONLY) == (3, 2)
    daily, weekly = prompts.asked
    assert "ЩОДЕННА" in daily["message"]
    assert [choice["value"] for choice in daily["choices"]] == [1, 2, 3]
    assert daily["default"] == 1
    assert "ЗАВДАННЯ" in weekly["message"]
    # За замовчуванням - по черзі, як і було до варіантів.
    assert [choice["value"] for choice in weekly["choices"]] == [tv.ROTATION, 1, 2, 3]
    assert weekly["default"] == tv.ROTATION
    assert "По черзі" in weekly["choices"][0]["name"]


# --- документи ----------------------------------------------------------------------


def test_daily_br_uses_chosen_variant(monkeypatch):
    _install_daily(monkeypatch)
    monkeypatch.setattr(daily_br_module, "PARAGRAPH_MAP", _BASE)
    rows = [{"ЗВАННЯ": "солдат", "ПІБ": "ПЕРШИЙ Перший Першович"}]

    doc = Document()
    with tv.text_variants_in_use(daily=2):
        daily_br_module.generate_content_br(doc, "підрозділ1", rows)
        daily_br_module.generate_content_br(doc, "підрозділ2", rows)
    daily_br_module.generate_content_br(doc, "підрозділ1", rows)

    text = "\n".join(paragraph.text for paragraph in doc.paragraphs)
    battalion = daily_br_module.SHORT_UNIT_BATTALION
    assert f"Перший абзац, варіант 2 {battalion}." in text
    assert "Другий абзац." in text  # варіанта 2 для Підрозділу 2 немає - абзац варіанта 1
    assert text.count(f"Перший абзац {battalion}.") == 1  # поза генерацією - знову варіант 1


def test_daily_log_war_extract_uses_chosen_variant(monkeypatch):
    _install_daily(monkeypatch)
    monkeypatch.setattr(daily_extract_module, "PARAGRAPH_MAP", _BASE)
    monkeypatch.setattr(daily_extract_module, "PARAGRAPH_MAP_FOR_EXTRACT", _BASE_EXTRACT)
    monkeypatch.setattr(daily_extract_module, "setup_combat_log_extract_document", lambda *a: None)
    monkeypatch.setattr(daily_extract_module, "save_combat_log_extract_war", lambda *a: None)
    written = []
    monkeypatch.setattr(daily_extract_module, "generate_main_combat_log_extract_war_every_day",
                        lambda doc, day, content, content_log: written.append((content, content_log)))
    people = {"підрозділ1": [{"ЗВАННЯ": "солдат", "ПІБ": "ПЕРШИЙ Перший Першович"}],
              "підрозділ2": [{"ЗВАННЯ": "сержант", "ПІБ": "ДРУГИЙ Другий Другович"}]}

    with tv.text_variants_in_use(daily=2):
        daily_extract_module.generate_extract_log_war_general_br_every_day(
            Document(), datetime(2026, 7, 2), {}, people, people)

    content, content_log = written[0]
    assert "Перший абзац, варіант 2" in content and "Другий абзац. сержант ДРУГИЙ" in content
    assert "Перший абзац, варіант 2, виконано. солдат ПЕРШИЙ" in content_log
    assert "Другий абзац виконано. сержант ДРУГИЙ" in content_log


_WEEK = {"01.07.2026": {"бат": "87"}, "07.07.2026": {"бат": "102"}}
_TASKS = [[("Підрозділ 1", "Перший варіант")], [("Підрозділ 1", "Другий варіант")], [("Підрозділ 1", "Третій варіант")]]


def test_weekly_task_uses_chosen_variant_for_every_bat(monkeypatch):
    monkeypatch.setattr(weekly_task_module, "NUMBER_OF_DOCUMENTS_BRS_EVERY_WEEK", _WEEK)
    monkeypatch.setattr(weekly_task_module, "TASK_ORDER_VARIANTS", _TASKS)

    def tasks_of(day):
        doc = Document()
        weekly_task_module.generate_order_section(doc, day)
        return "\n".join(paragraph.text for paragraph in doc.paragraphs)

    # По черзі (як раніше): перше ЗАВДАННЯ місяця - варіант 1, друге - варіант 2.
    assert "Перший варіант" in tasks_of(datetime(2026, 7, 1))
    assert "Другий варіант" in tasks_of(datetime(2026, 7, 7))
    with tv.text_variants_in_use(weekly=3):
        assert "Третій варіант" in tasks_of(datetime(2026, 7, 1))
        assert "Третій варіант" in tasks_of(datetime(2026, 7, 7))


def test_weekly_log_war_extract_uses_chosen_variant(monkeypatch):
    monkeypatch.setattr(weekly_extract_module, "TASK_ORDER_VARIANTS", _TASKS)

    assert weekly_extract_module._tasks_text_for(0) == "Підрозділ 1. Перший варіант"
    with tv.text_variants_in_use(weekly=2):
        assert weekly_extract_module._tasks_text_for(0) == "Підрозділ 1. Другий варіант"


def test_process_generate_br_generates_with_chosen_variants_and_warns_on_fallbacks(monkeypatch, capsys):
    _install_daily(monkeypatch)
    seen = []
    monkeypatch.setattr(process_module, "create_or_clear_output_directory", lambda *a, **kw: None)
    monkeypatch.setattr(process_module, "find_higher_commander", lambda *a, **kw: {})
    monkeypatch.setattr(process_module, "generate_content_br_general", lambda *a, **kw: {})
    monkeypatch.setattr(process_module, "generate_documents_br_general",
                        lambda *a, **kw: seen.append((tv.chosen_daily_variant(), tv.weekly_variant_index(0))))
    monkeypatch.setattr(process_module, "generate_extract_log_war_general_br_every_day", lambda *a, **kw: None)
    monkeypatch.setattr(process_module, "generate_documents_br_save", lambda *a, **kw: None)
    monkeypatch.setattr(process_module, "write_launcher", lambda folder: "")
    monkeypatch.setattr(process_module, "MONTH", "07")
    monkeypatch.setattr(process_module, "YEAR", "2026")
    monkeypatch.setattr(process_module, "NUMBER_OF_DOCUMENTS_BRS_EVERY_DAY", {"01.07.2026": {"бат": "88", "брг": "1"}})
    monkeypatch.setattr(process_module, "NUMBER_OF_DOCUMENTS_BRS_EVERY_WEEK", {})
    monkeypatch.setattr(process_module, "SEQUENCE", ["Підрозділ 1", "Підрозділ 2"])

    process_module.process_generate_br([datetime(2026, 7, 1)], [], [], "НАЗВА", "36T TT 12345 67890",
                                       daily_variant=2, weekly_variant=3)

    assert seen and set(seen) == {(2, 2)}
    out = capsys.readouterr().out
    assert "ЩОДЕННА, варіант 2: немає абзацу для Підрозділ 2 - узято абзац варіанта 1" in out
    assert tv.chosen_daily_variant() == 1
