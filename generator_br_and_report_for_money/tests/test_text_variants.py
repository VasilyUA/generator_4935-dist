"""Варіанти абзаців ЩОДЕННА і ЗАВДАННЯ, обрані в терміналі (content/text_variants.py,
user_input.py::_ask_text_variants) - на вигаданих текстах."""
import sys
from datetime import datetime
from pathlib import Path

import pytest

sys.path.append(str(Path(__file__).resolve().parent.parent))

from docx import Document

import content.text_variants as tv
import generators.generate_documents_br_every_day as daily_br_module
import generators.generate_documents_br_weekly_task as weekly_task_module
import generators.generate_documents_combat_log_extract_war_every_week as weekly_extract_module
import generators.generate_extract_log_war_general_br_every_day as daily_extract_module
import process_generate_br as process_module
import user_input
from run_mode_prompt import RUN_MODE_ALL, RUN_MODE_BR_ONLY, RUN_MODE_REPORT_ONLY
from utils.project_settings import build_positions
from utils.settings_book import SettingsStop

_DAY = datetime(2026, 7, 2)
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

    assert tv.daily_paragraphs(_BASE, _DAY) == _BASE
    with tv.text_variants_in_use(daily=2):
        assert tv.daily_paragraphs(_BASE, _DAY) == {"підрозділ1": "Перший абзац, варіант 2 {battalion}.", "підрозділ2": "Другий абзац."}
        assert tv.daily_extract_paragraphs(_BASE_EXTRACT, _DAY)["підрозділ1"] == "Перший абзац, варіант 2, виконано."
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


def _daily_order_text(monkeypatch, day, section_lists):
    """Текст ЩОДЕННА за день day - лише абзаци підрозділів, без шапки й підписів."""
    for name in ("generate_head_documents_br", "generate_basic_header_br_documents", "generate_footer_br"):
        monkeypatch.setattr(daily_br_module, name, lambda *a: None)
    doc = Document()
    daily_br_module.generate_documents_br_general(doc, day, [], section_lists, {}, {}, "НАЗВА", "36T TT 12345 67890")
    return "\n".join(paragraph.text for paragraph in doc.paragraphs)


def test_daily_br_uses_chosen_variant(monkeypatch):
    _install_daily(monkeypatch)
    monkeypatch.setattr(daily_br_module, "PARAGRAPH_MAP", _BASE)
    rows = [{"ЗВАННЯ": "солдат", "ПІБ": "ПЕРШИЙ Перший Першович"}]

    def text_of_order():
        return _daily_order_text(monkeypatch, _DAY, {"підрозділ1": rows, "підрозділ2": rows})

    with tv.text_variants_in_use(daily=2):
        text = text_of_order()
    battalion = daily_br_module.SHORT_UNIT_BATTALION
    assert f"Перший абзац, варіант 2 {battalion}." in text
    assert "Другий абзац." in text  # варіанта 2 для Підрозділу 2 немає - абзац варіанта 1
    assert f"Перший абзац {battalion}." in text_of_order()  # поза генерацією - знову варіант 1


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

    assert weekly_extract_module._tasks_text_for(0, "01.07.2026", "01.07.2026") == "Підрозділ 1. Перший варіант"
    with tv.text_variants_in_use(weekly=2):
        assert weekly_extract_module._tasks_text_for(0, "01.07.2026", "01.07.2026") == "Підрозділ 1. Другий варіант"


# --- позиції за датою документа -------------------------------------------------------

_LAST_FORMER_DAY, _FIRST_NEW_DAY = datetime(2026, 12, 11), datetime(2026, 12, 12)
_PEOPLE = {"підрозділ1": [{"ЗВАННЯ": "солдат", "ПІБ": "ТРЕТІЙ Третій Третьович"}]}


def _use_positions(monkeypatch, *rows):
    """Позиції (підрозділ, тип, {заголовок колонки: назва}) замість справжніх з книги."""
    monkeypatch.setattr(tv, "POSITIONS", build_positions({"positions": [
        {"subdivisions": [owner], "type": position_type, "names": names} for owner, position_type, names in rows]}))


@pytest.fixture
def renamed(monkeypatch):
    """ПВ «ПЕРШИЙ» Підрозділу 1 з 12.12.2026 називається «ДРУГИЙ»."""
    _use_positions(monkeypatch, ("Підрозділ 1", "ПВ", {"Назва позиції": "ПЕРШИЙ", "Назва з 12.12.2026": "ДРУГИЙ"}))


def test_daily_order_has_only_positions_valid_on_its_day(monkeypatch, renamed):
    monkeypatch.setattr(daily_br_module, "PARAGRAPH_MAP", {"підрозділ1": "Обороняти {ПВ} у смузі {battalion}."})

    former = _daily_order_text(monkeypatch, _LAST_FORMER_DAY, _PEOPLE)
    new = _daily_order_text(monkeypatch, _FIRST_NEW_DAY, _PEOPLE)

    assert "Обороняти ПВ «ПЕРШИЙ» у смузі" in former and "ДРУГИЙ" not in former
    assert "Обороняти ПВ «ДРУГИЙ» у смузі" in new and "ПЕРШИЙ" not in new


@pytest.mark.parametrize("day, name", [(_LAST_FORMER_DAY, "ПЕРШИЙ"), (_FIRST_NEW_DAY, "ДРУГИЙ")])
def test_daily_log_war_extract_has_positions_of_its_day_in_both_points(monkeypatch, renamed, day, name):
    """Пункт 6 витягу за 12.12 - про БР від 11.12, але й у ньому назви, чинні 12.12:
    так перейменовані позиції названо в самому ЖБД."""
    monkeypatch.setattr(daily_extract_module, "PARAGRAPH_MAP", {"підрозділ1": "Обороняти {ПВ}."})
    monkeypatch.setattr(daily_extract_module, "PARAGRAPH_MAP_FOR_EXTRACT", {"підрозділ1": "Обороняв {ПВ}."})
    monkeypatch.setattr(daily_extract_module, "setup_combat_log_extract_document", lambda *a: None)
    monkeypatch.setattr(daily_extract_module, "save_combat_log_extract_war", lambda *a: None)
    written = []
    monkeypatch.setattr(daily_extract_module, "generate_main_combat_log_extract_war_every_day",
                        lambda doc, day, content, content_log: written.append((content, content_log)))

    daily_extract_module.generate_extract_log_war_general_br_every_day(Document(), day, {}, _PEOPLE, _PEOPLE)

    [(point_5, point_6)] = written
    assert f"Обороняти ПВ «{name}»." in point_5 and f"Обороняв ПВ «{name}»." in point_6


_DECEMBER = {"07.12.2026": {"бат": "87"}, "12.12.2026": {"бат": "102"}}
_POSITION_TASKS = [[("Підрозділ 1 (оборона {ПВ Підрозділ 1})", "Обороняти {назва ПВ Підрозділ 1}")]]


def test_weekly_task_has_only_positions_valid_on_its_day(monkeypatch, renamed):
    monkeypatch.setattr(weekly_task_module, "NUMBER_OF_DOCUMENTS_BRS_EVERY_WEEK", _DECEMBER)
    monkeypatch.setattr(weekly_task_module, "TASK_ORDER_VARIANTS", _POSITION_TASKS)

    for day, name in ((datetime(2026, 12, 7), "ПЕРШИЙ"), (_FIRST_NEW_DAY, "ДРУГИЙ")):
        doc = Document()
        weekly_task_module.generate_order_section(doc, day)
        [task] = [paragraph for paragraph in doc.paragraphs if "Обороняти" in paragraph.text]
        assert task.text == f"Підрозділ 1 (оборона ПВ «{name}»). Обороняти «{name}»"
        # Підрозділ - жирним, як і раніше.
        assert "".join(run.text for run in task.runs if run.bold) == f"Підрозділ 1 (оборона ПВ «{name}»)"


def test_weekly_log_war_extract_has_positions_of_its_day_in_both_points(monkeypatch, renamed):
    monkeypatch.setattr(weekly_extract_module, "NUMBER_OF_DOCUMENTS_BRS_EVERY_WEEK", _DECEMBER)
    monkeypatch.setattr(weekly_extract_module, "get_number_br", lambda day: {"брг": "1", **_DECEMBER.get(day, {})})
    monkeypatch.setattr(weekly_extract_module, "TASK_ORDER_VARIANTS", _POSITION_TASKS)

    def extract(day):
        doc = Document()
        weekly_extract_module.generate_main_combat_log_extract_war_every_week(doc, day)
        return doc.tables[-1].cell(1, 1).text

    assert "Підрозділ 1 (оборона ПВ «ПЕРШИЙ»). Обороняти «ПЕРШИЙ»" in extract("07.12.2026")
    text = extract("12.12.2026")
    assert "№87 від 07.12.2026" in text  # пункт 6 - про попереднє ЗАВДАННЯ
    assert text.count("Підрозділ 1 (оборона ПВ «ДРУГИЙ»). Обороняти «ДРУГИЙ»") == 2 and "ПЕРШИЙ" not in text


def test_days_without_position_names_stop_with_what_to_do(monkeypatch, capsys):
    """Краще зупинитись до генерації, ніж сформувати БР без позицій."""
    names = {"Назва позиції": "ПЕРШИЙ", "Назва з 12.12.2026": "ЗНЯТО", "Назва з 15.12.2026": "ДРУГИЙ",
             "Назва з 21.12.2026": "ЗНЯТО", "Назва з 22.12.2026": "ТРЕТІЙ"}
    _use_positions(monkeypatch, ("Підрозділ 1", "ПВ", names), ("Підрозділ 2", "ПВ", names))
    monkeypatch.setattr(tv, "PARAGRAPH_MAP_VARIANTS", {1: {"підрозділ1": "Обороняти {ПВ}."}})
    monkeypatch.setattr(tv, "PARAGRAPH_MAP_FOR_EXTRACT_VARIANTS", {1: {}})
    monkeypatch.setattr(tv, "TASK_ORDER_VARIANTS", [[("Підрозділ 1", "Допомога на {ПВ Підрозділ 2}")]])

    with pytest.raises(SettingsStop):
        tv.check_positions("12", "2026", "НАЛАШТУВАННЯ.xlsx")

    out = capsys.readouterr().out
    assert "на ці дні 12.2026 немає чинних назв" in out
    assert "  ПВ (Підрозділ 1, Підрозділ 2) - 12.12-14.12, 21.12\n" in out
    assert "Відкрийте НАЛАШТУВАННЯ.xlsx в Excel, аркуш «Позиції»." in out
    assert "у вільну колонку «Назва з дд.мм.рррр»" in out
    # В інших місяцях назви є щодня.
    assert tv.check_positions("11", "2026") is None and tv.check_positions(1, 2027) is None
    assert capsys.readouterr().out == ""


@pytest.mark.parametrize("run_mode, checked", [(RUN_MODE_ALL, True), (RUN_MODE_BR_ONLY, True), (RUN_MODE_REPORT_ONLY, False)])
def test_positions_are_checked_before_questions_and_only_for_orders(monkeypatch, run_mode, checked):
    class Asked(Exception):
        pass

    def first_question(run_mode):
        raise Asked

    months = []
    monkeypatch.setattr(user_input, "check_positions", lambda month, year: months.append((month, year)))
    monkeypatch.setattr(user_input, "_ask_entry_exit", first_question)

    with pytest.raises(Asked):
        user_input.gather_inputs(run_mode=run_mode)

    assert months == ([(user_input.MONTH, user_input.YEAR)] if checked else [])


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
