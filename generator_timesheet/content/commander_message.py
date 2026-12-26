"""Повідомлення командирам підрозділів: що виправити у своїх файлах БЧС
(формат - за зразком користувача). Один файл на всі звіти - аркуші
mis_match.xlsx "Розбіжності БЧС" (content/payment_mismatch_checker.py),
"Розбіжності Відомість" (content/rop_vop_statement.py), а нижче (прохання
користувача 18.12.2026) - "Рапорти підрозділів" (content/unit_report_checker.py)
і "Відомості підрозділів" (content/unit_schedule_checker.py).

Розділ - заголовок, далі групи за підрозділом (у порядку записів, з
порожнім рядком між групами). У групі - "<підрозділ> <ПІБ> - <що
виправити>", а кожне наступне виправлення - окремим рядком з табуляцією.
Джерела з тим самим заголовком (обидві звірки з БЧС) - один розділ."""

import os
from datetime import timedelta

MESSAGE_HEADER = "Командири підрозділів нижчевказаних виправте табель в своїх файлах БЧС для військовослужбовців:"
NOT_IN_ROSTER_ISSUE = "ПІБ не знайдено в ОБЛІК - перевірте написання"
_SHOULD_BE_ISSUE = "статус має бути ({})"
# Рішення користувача: командир має бачити, що зробити (прибрати категорію з
# файлу БЧС), а не лише факт "у відомості порожньо"; "батальйонній" - щоб було
# ясно, про яку відомість ідеться (теж рішення користувача).
EMPTY_SCHEDULE_ISSUE = "у файлі БЧС потрібно забрати {}, бо у батальйонній відомості РОП/ВОП за цей час не подано"
_NO_SUBDIVISION = "—"

# Джерела записів у тому порядку, в якому вони йдуть у файлі (за зразком
# користувача - спершу звірка з БЧС, потім з відомістю), хоч би в якому
# порядку працювали генератори.
PAYMENTS_SOURCE = "error_mis_statuses"
SCHEDULE_SOURCE = "error_mis_statuses_Відомість"
UNIT_REPORTS_SOURCE = "unit_reports"
UNIT_SCHEDULES_SOURCE = "unit_schedules"
_SOURCES = (PAYMENTS_SOURCE, SCHEDULE_SOURCE, UNIT_REPORTS_SOURCE, UNIT_SCHEDULES_SOURCE)

# {абсолютний шлях файлу повідомлення: {джерело: записи}}. Звіти пишуть різні
# генератори ("Розпочати генерацію з перевіркою" - один за одним в одному запуску), тож файл
# перебудовується з усіх джерел, записаних у нього за цей запуск. Іншого
# вмісту там бути не може: index.py очищає output/ на початку кожного запуску.
_entries_by_path = {}


def date_issues(values_by_date, issue=_SHOULD_BE_ISSUE):
    """{дата: значення} -> ["дд.мм.рррр-дд.мм.рррр статус має бути (...)"] (issue
    - текст після дат, зі значенням у {}). Дні поспіль з тим самим значенням
    дають один проміжок."""
    ranges = []
    for date_value in sorted(values_by_date):
        shown = values_by_date[date_value]
        last = ranges[-1] if ranges else None
        if last and last[2] == shown and last[1] + timedelta(days=1) == date_value:
            last[1] = date_value
        else:
            ranges.append([date_value, date_value, shown])
    return [
        f"{start:%d.%m.%Y}{'' if start == end else f'-{end:%d.%m.%Y}'} {issue.format(shown)}"
        for start, end, shown in ranges
    ]


def compose_message(entries, header=MESSAGE_HEADER):
    """[(підрозділ, ПІБ, [що виправити])] -> текст розділу з заголовком
    header ("" - нема про що писати). Той самий підрозділ, записаний по-різному ("1 X" / "1 x"),
    - одна група; та сама людина в кількох записах - один рядок без повторів."""
    groups = {}  # нормалізований підрозділ -> (як показати, {ПІБ: [що виправити]})
    for subdivision, pib, issues in entries:
        if not issues:
            continue
        shown = str(subdivision or _NO_SUBDIVISION).strip()
        _shown, people = groups.setdefault(" ".join(shown.lower().split()), (shown, {}))
        person_issues = people.setdefault(pib, [])
        person_issues.extend(issue for issue in issues if issue not in person_issues)
    if not groups:
        return ""
    blocks = [
        "\n".join(
            f"{shown} {pib} - {issues[0]}" + "".join(f"\n\t{issue}" for issue in issues[1:])
            for pib, issues in people.items()
        )
        for shown, people in groups.values()
    ]
    return header + "\n" + "\n\n".join(blocks) + "\n"


def update_message_file(output_path, source, entries, header=MESSAGE_HEADER):
    """Записує записи source (одне з _SOURCES) з заголовком розділу header
    для файлу output_path і перебудовує файл з усіх його джерел у порядку
    _SOURCES (джерела з тим самим заголовком - один розділ: той самий
    підрозділ чи людина з обох звітів - одна група, один рядок). Повертає
    output_path або None, якщо писати нема про що - тоді файл не створюється,
    як і самі звіти розбіжностей."""
    by_source = _entries_by_path.setdefault(os.path.abspath(output_path), {})
    by_source[source] = (header, list(entries))
    sections = {}  # заголовок -> записи, у порядку _SOURCES
    for name in _SOURCES:
        if name in by_source:
            section_header, section_entries = by_source[name]
            sections.setdefault(section_header, []).extend(section_entries)
    text = "\n".join(part for part in (compose_message(items, title) for title, items in sections.items()) if part)
    if not text:
        return None
    os.makedirs(os.path.dirname(output_path) or ".", exist_ok=True)
    with open(output_path, "w", encoding="utf-8") as message_file:
        message_file.write(text)
    return output_path
