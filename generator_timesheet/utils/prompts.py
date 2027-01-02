from datetime import date, datetime, timedelta

from InquirerPy.prompts.checkbox import CheckboxPrompt
from InquirerPy.prompts.input import InputPrompt
from InquirerPy.prompts.list import ListPrompt
from InquirerPy.separator import Separator


def ask_yes_no(message, default):
    return ListPrompt(
        message=message,
        choices=[
            {"name": "Ні", "value": False},
            {"name": "Так", "value": True},
        ],
        default=default,
    ).execute()


def _update_group_rows(choices):
    """Рядок "усі" позначений, лише коли позначено кожну галочку його групи."""
    enabled = {choice["value"] for choice in choices if choice["enabled"]}
    for choice in choices:
        if isinstance(choice["value"], tuple):
            choice["enabled"] = enabled.issuperset(choice["value"])


def _toggle(choices, selected):
    """Пробіл на рядку selected: на рядку "усі" (значення - кортеж значень
    групи) - уся група разом, на звичайному - лише він."""
    selected["enabled"] = not selected["enabled"]
    if isinstance(selected["value"], tuple):
        for choice in choices:
            if choice["value"] in selected["value"]:
                choice["enabled"] = selected["enabled"]
    _update_group_rows(choices)


class _Checklist(CheckboxPrompt):
    """CheckboxPrompt, який вміє рядки "усі" (див. ask_checked)."""

    def _handle_toggle_choice(self, _event):
        _toggle(self.content_control.choices, self.content_control.selection)

    def _handle_toggle_all(self, event, value=None):
        super()._handle_toggle_all(event, value)
        _update_group_rows(self.content_control.choices)


def _checklist_choice(choice):
    if isinstance(choice, str):
        return Separator(choice)
    if len(choice) == 2:
        return {"name": choice[0], "value": tuple(choice[1]), "enabled": False}
    return {"name": choice[0], "value": choice[1], "enabled": choice[2]}


def _chosen_text(choices, names):
    """Що написати після Enter: замість усіх галочок групи - лише її рядок "усі"."""
    values = {choice[1]: choice[0] for choice in choices if not isinstance(choice, str) and len(choice) == 3}
    covered = {values[value] for choice in choices if not isinstance(choice, str) and len(choice) == 2 and choice[0] in names
               for value in choice[1]}
    return ", ".join(name for name in names if name not in covered) or "нічого"


def ask_checked(message, choices):
    """Список з галочками: choices - [(назва, значення, чи стоїть галочка)].
    Рядок замість трійки - заголовок групи, на який курсор не стає; пара
    (назва, [значення]) - рядок "усі", що ставить чи знімає всі ці галочки разом
    (прохання користувача 28.12.2026). Повертає значення позначених у тому
    самому порядку, без рядків "усі"."""
    items = [_checklist_choice(choice) for choice in choices]
    _update_group_rows([item for item in items if not isinstance(item, Separator)])
    chosen = _Checklist(
        message=message,
        choices=items,
        instruction="(пробіл - поставити чи зняти галочку, Enter - готово)",
        enabled_symbol="[x]",
        disabled_symbol="[ ]",
        max_height="100%",  # типові 70% вікна сховали б частину довгого списку
        transformer=lambda names: _chosen_text(choices, names),
    ).execute()
    return [value for value in chosen if not isinstance(value, tuple)]


def _is_valid_date_text(text):
    try:
        datetime.strptime(text, "%d.%m.%Y")
    except (TypeError, ValueError):
        return False
    return True


def ask_date(message, default):
    """Текстове поле дд.мм.рррр; Enter лишає default. Повертає datetime.date,
    як і решта дат проєкту."""
    text = InputPrompt(
        message=message,
        default=default.strftime("%d.%m.%Y"),
        validate=_is_valid_date_text,
        invalid_message="❌ Дата має бути у форматі дд.мм.рррр.",
    ).execute()
    return datetime.strptime(text, "%d.%m.%Y").date()


_CHOOSE_DATE = "обрати"


def ask_recent_date(message, today=None):
    """Дата трьома варіантами (рішення користувача): учорашня, сьогоднішня
    (типово, як і раніше Enter) чи "Обрати дату" - тоді текстове поле
    дд.мм.рррр з тим самим питанням (ask_date, Enter - сьогодні). Повертає
    datetime.date."""
    today = today or date.today()
    yesterday = today - timedelta(days=1)
    choice = ListPrompt(
        message=message,
        choices=[
            {"name": f"Вчорашня дата ({yesterday:%d.%m.%Y})", "value": yesterday},
            {"name": f"Сьогоднішня дата ({today:%d.%m.%Y})", "value": today},
            {"name": "Обрати дату", "value": _CHOOSE_DATE},
        ],
        default=today,
    ).execute()
    return ask_date(message, default=today) if choice == _CHOOSE_DATE else choice
