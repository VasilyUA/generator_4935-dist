"""Текст тим, хто має виправити, під таблицями mis_match.xlsx
(content/commander_message.py)."""

from datetime import date

import content.commander_message as cm


def test_one_group_per_subdivision_and_one_line_per_person():
    entries = [
        ("1 абв", "ПЕРШИЙ Перший Перший", cm.date_issues({date(2026, 10, 26): "Навч", date(2026, 10, 27): "Навч"})),
        ("вг", "ДРУГИЙ Другий Другий", ["Звання: сержант"]),
        ("де", "ТРЕТІЙ Третій Третій", cm.date_issues({date(2026, 10, 26): 170})),
        ("ВГ", "ДРУГИЙ Другий Другий", cm.date_issues({date(2026, 10, 27): 70}) + ["Звання: сержант"]),
    ]

    assert cm.compose_message(entries) == (
        "Командири підрозділів нижчевказаних виправте табель в своїх файлах БЧС для військовослужбовців:\n"
        "1 абв ПЕРШИЙ Перший Перший - 26.10.2026-27.10.2026 статус має бути (Навч)\n"
        "\n"
        "вг ДРУГИЙ Другий Другий - Звання: сержант\n"
        "\t27.10.2026 статус має бути (70)\n"
        "\n"
        "де ТРЕТІЙ Третій Третій - 26.10.2026 статус має бути (170)\n"
    )
    assert cm.people_in(entries) == 3


def test_header_can_be_replaced():
    text = cm.compose_message([("вг", "ПЕРШИЙ Перший Перший", ["нове"])], header="Свій заголовок:")

    assert text == "Свій заголовок:\nвг ПЕРШИЙ Перший Перший - нове\n"


def test_nothing_to_say_is_an_empty_text():
    entries = [("вг", "ПЕРШИЙ Перший Перший", [])]

    assert cm.compose_message(entries) == ""
    assert cm.people_in(entries) == 0


def test_empty_value_is_said_in_words_not_with_a_dash():
    """Прохання користувача 29.12.2026: "статус має бути (—)" - неправильне
    повідомлення, треба словами, що статусу не має бути."""
    values = {date(2026, 12, 13): "—", date(2026, 12, 14): None, date(2026, 12, 15): "-", date(2026, 12, 16): "РВЗ"}

    assert cm.date_issues(values) == ["13.12.2026-15.12.2026 статусу не має бути", "16.12.2026 статус має бути (РВЗ)"]
