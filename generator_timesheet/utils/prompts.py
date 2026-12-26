from datetime import date, datetime, timedelta

from InquirerPy.prompts.input import InputPrompt
from InquirerPy.prompts.list import ListPrompt


def ask_yes_no(message, default):
    return ListPrompt(
        message=message,
        choices=[
            {"name": "Ні", "value": False},
            {"name": "Так", "value": True},
        ],
        default=default,
    ).execute()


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
