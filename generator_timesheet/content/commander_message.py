"""Тексти тим, хто має виправити свої файли: командирам підрозділів (файли
БЧС, рапорти й відомості; формат - за зразком користувача) і тим, хто веде
книги addons. Пишуться під таблицею свого аркуша mis_match.xlsx
(content/unit_check_sheet.write_message).

Текст - заголовок, далі групи за підрозділом (у порядку записів, з порожнім
рядком між групами). У групі - "<підрозділ> <ПІБ> - <що виправити>", а кожне
наступне виправлення - окремим рядком з відступом."""

from datetime import timedelta

MESSAGE_HEADER = "Командири підрозділів нижчевказаних виправте табель в своїх файлах БЧС для військовослужбовців:"
NOT_IN_ROSTER_ISSUE = "ПІБ не знайдено в ОБЛІК - перевірте написання"
_SHOULD_BE_ISSUE = "статус має бути ({})"
# Порожньо в ОБЛІК - словами, а не прочерком (прохання користувача 29.12.2026:
# "статус має бути (—)" - неправильне повідомлення).
NO_STATUS_ISSUE = "статусу не має бути"
_EMPTY_VALUES = ("", "-", "–", "—")
# Рішення користувача: командир має бачити, що зробити (прибрати категорію з
# файлу БЧС), а не лише факт "у відомості порожньо"; "батальйонній" - щоб було
# ясно, про яку відомість ідеться (теж рішення користувача).
EMPTY_SCHEDULE_ISSUE = "у файлі БЧС потрібно забрати {}, бо у батальйонній відомості РОП/ВОП за цей час не подано"
_NO_SUBDIVISION = "—"


def is_empty(value):
    """Чи значення порожнє: клітинка без нічого чи з самим прочерком."""
    return value is None or str(value).strip() in _EMPTY_VALUES


def date_issues(values_by_date, issue=_SHOULD_BE_ISSUE):
    """{дата: значення} -> ["дд.мм.рррр-дд.мм.рррр статус має бути (...)"] (issue
    - текст після дат, зі значенням у {}). Дні поспіль з тим самим значенням
    дають один проміжок. Порожнє значення - NO_STATUS_ISSUE."""
    ranges = []
    for date_value in sorted(values_by_date):
        shown = values_by_date[date_value]
        shown = None if is_empty(shown) else shown
        last = ranges[-1] if ranges else None
        if last and last[2] == shown and last[1] + timedelta(days=1) == date_value:
            last[1] = date_value
        else:
            ranges.append([date_value, date_value, shown])
    return [
        f"{start:%d.%m.%Y}{'' if start == end else f'-{end:%d.%m.%Y}'} "
        f"{NO_STATUS_ISSUE if shown is None else issue.format(shown)}"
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


def people_in(entries):
    """Скільки людей (рядків) у тексті compose_message(entries)."""
    return len({(" ".join(str(subdivision or "").lower().split()), pib)
                for subdivision, pib, issues in entries if issues})
