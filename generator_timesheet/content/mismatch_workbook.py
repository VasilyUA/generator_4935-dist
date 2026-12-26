"""Один файл розбіжностей output/mis_match.xlsx для всіх звірок (рішення
користувача 15.12.2026): кожна звірка пише лише свої аркуші, а чужі
лишаються як були.

Хто чим володіє:
- "Розбіжності БЧС" - payment_mismatch_checker.write_mismatch_report;
- "Розбіжності Відомість" - rop_vop_statement.write_schedule_mismatch_report;
- "між собою - <книга>" - addon_cross_checker.write_addon_conflicts_report;
- "Рапорти підрозділів" - unit_report_checker;
- "Відомості підрозділів" - unit_schedule_checker;
- "Виплати - посада і ВЛК" - payment_eligibility (ОБЛІК для виплат: 10 тис.
  без посади, лікування понад 4 місяці без чинного строку у ВЛК чи за 100
  тис. не через поранення);
- усі інші аркуші (аркуш на кожну книгу addons, "Застереження") -
  addon_mismatch_checker.write_addon_mismatch_report.

Повторний запис звірки замінює лише її аркуші. Звірка без розбіжностей
прибирає свої старі аркуші; якщо аркушів не лишилося, файл видаляється.

Аркуш "Зміст" нічий: його наново будує кожне збереження (save_report_book),
якщо аркушів звірок два й більше (прохання користувача 22.12.2026 - "не
розумію, в чому mis_match"). Перший у книзі й відкривається першим: що це за
файл, кожен аркуш - посиланням, що на ньому перевірено і що робити."""

import io
import os
from datetime import datetime

from content.excel_compat import empty_workbook, load_workbook, save_workbook
from content.unit_check_sheet import write_contents_sheet

PAYMENT_SHEET_TITLE = "Розбіжності БЧС"
SCHEDULE_SHEET_TITLE = "Розбіжності Відомість"
UNIT_REPORTS_SHEET_TITLE = "Рапорти підрозділів"
UNIT_SCHEDULES_SHEET_TITLE = "Відомості підрозділів"
PAYMENT_RULES_SHEET_TITLE = "Виплати - посада і ВЛК"
CONTENTS_SHEET_TITLE = "Зміст"
ADDON_WARNINGS_SHEET_TITLE = "Застереження"
CROSS_CHECK_SHEET_PREFIX = "між собою - "

_FIXED_TITLES = frozenset(
    title.lower() for title in
    (PAYMENT_SHEET_TITLE, SCHEDULE_SHEET_TITLE, UNIT_REPORTS_SHEET_TITLE, UNIT_SCHEDULES_SHEET_TITLE,
     PAYMENT_RULES_SHEET_TITLE, CONTENTS_SHEET_TITLE)
)
_IGNORE_HINT = "Хибне - внесіть у НАЛАШТУВАННЯ.xlsx → «Ігнорування розбіжностей» (звірка «{}»)."
_ONE_DAY_HINT = "Назавтра цих розбіжностей тут уже не буде: звіряється лише обрана дата."
# Аркуш -> (що перевірено, що робити) - для "Змісту".
_SHEET_DESCRIPTIONS = {
    PAYMENT_SHEET_TITLE.lower(): (
        "ОБЛІК для виплат проти файлів БЧС підрозділів (resources/information_unit): дні, де значення різні.",
        "Уточніть у підрозділу, де правильно, і виправте ОБЛІК чи файл БЧС."),
    SCHEDULE_SHEET_TITLE.lower(): (
        "Відомість РОП/ВОП, обчислена з ОБЛІК, проти відомостей resources/schedule.",
        "Виправте ОБЛІК чи відомість. Поки розбіжності є, Відомість не зберігається."),
    UNIT_REPORTS_SHEET_TITLE.lower(): (
        "Рапорти підрозділів проти рапорту батальйону, лише зміни за обрану дату: хто прибув чи вибув тільки в "
        "одному з них або з іншою датою.",
        "Уточніть у командира й виправте рапорт, де помилка. " + _ONE_DAY_HINT),
    UNIT_SCHEDULES_SHEET_TITLE.lower(): (
        "Відомості РОП-ВОП підрозділів проти ТАБЕЛЯ у файлах БЧС, лише за обрану дату: де роп/воп не збігається "
        "з 70/170.",
        "Уточніть у командира, де правильно, і виправте відомість чи файл БЧС. " + _ONE_DAY_HINT),
    PAYMENT_RULES_SHEET_TITLE.lower(): (
        "Виплати, які фінчастина не прийме: 10 тис. людині не на посаді; лікування понад 4 місяці, коли строку "
        "тривалого лікування у ВЛК немає чи він закінчився або коли 100 тис. платять не через поранення.",
        "Виправте ОБЛІК для виплат або внесіть у книги addons наказ про посаду чи ВЛК. "
        + _IGNORE_HINT.format(PAYMENT_RULES_SHEET_TITLE)),
    ADDON_WARNINGS_SHEET_TITLE.lower(): (
        "Люди, чий статус на аркуші «Алф2» book61 програма не знає, - їх з книгою не звірено.",
        "Перевірте цих людей вручну."),
}


def owns_title(title):
    """Власник одного аркуша з фіксованою назвою."""
    expected = title.lower()
    return lambda sheet_title: sheet_title.lower() == expected


def owns_cross_check(sheet_title):
    return sheet_title.lower().startswith(CROSS_CHECK_SHEET_PREFIX.lower())


def owns_addon(sheet_title):
    """Звірка з addons називає аркуші іменами книг, тож володіє всім, що не
    належить іншим звіркам."""
    return sheet_title.lower() not in _FIXED_TITLES and not owns_cross_check(sheet_title)


def describe_sheet(title):
    """(що перевірено, що робити) аркуша title - для "Змісту"."""
    known = _SHEET_DESCRIPTIONS.get(title.lower())
    if known:
        return known
    if owns_cross_check(title):
        book = title[len(CROSS_CHECK_SHEET_PREFIX):]
        return (f"Книги resources/addons між собою: книга «{book}» суперечить іншій книзі.",
                "Виправте книгу, де помилка.")
    return (f"ОБЛІК проти книги «{title}» з resources/addons: дні, де статус в ОБЛІК не такий, як у книзі.",
            "Виправте ОБЛІК чи книгу, де помилка. Хибне - внесіть у НАЛАШТУВАННЯ.xlsx → «Ігнорування "
            "розбіжностей».")


def _is_contents(ws):
    return ws.title.lower() == CONTENTS_SHEET_TITLE.lower()


def report_sheets(wb):
    """Аркуші звірок - усі, крім "Змісту"."""
    return [ws for ws in wb.worksheets if not _is_contents(ws)]


def _refresh_contents(wb):
    """"Зміст" наново: першим і відкритим, якщо аркушів звірок два й більше,
    інакше без нього (один аркуш і так відкривається одразу)."""
    for ws in list(wb.worksheets):
        if _is_contents(ws):
            wb.remove(ws)
    sheets = wb.worksheets
    if len(sheets) >= 2:
        write_contents_sheet(wb.create_sheet(CONTENTS_SHEET_TITLE, 0),
                             [(ws.title, *describe_sheet(ws.title)) for ws in sheets], datetime.now())
    if wb.worksheets:
        # Рівно один вибраний аркуш: два вибрані Excel відкриває "групою", і
        # тоді правка одного змінює й інший.
        wb.active = 0
        for index, ws in enumerate(wb.worksheets):
            ws.sheet_view.tabSelected = index == 0


def open_report_book(path, owns):
    """Книга для запису однієї звірки: наявний path без її старих аркушів
    (owns(title) - True для аркушів цієї звірки) або нова порожня книга."""
    if not os.path.exists(path):
        return empty_workbook()
    wb = _load_detached(path)
    for ws in list(wb.worksheets):
        if owns(ws.title):
            wb.remove(ws)
    return wb


def used_sheet_titles(wb):
    """Уже зайняті назви аркушів (у нижньому регістрі) - для унікальних назв
    нових аркушів (addon_mismatch_checker._sheet_title)."""
    return {ws.title.lower() for ws in wb.worksheets}


def save_report_book(wb, path):
    """Зберігає книгу (з оновленим "Змістом") й повертає path. Якщо аркушів
    звірок не лишилося - файл видаляється і повертається None."""
    if report_sheets(wb):
        _refresh_contents(wb)
        save_workbook(wb, path)
        return path
    _remove_file(path)
    return None


def drop_own_sheets(path, owns):
    """Звірка без розбіжностей: прибирає свої старі аркуші з path, якщо вони
    там є. Чужі аркуші не чіпаються, а файл без аркушів видаляється. Завжди
    повертає None - звіту цієї звірки немає."""
    if not os.path.exists(path):
        return None
    wb = _load_detached(path)
    own_sheets = [ws for ws in wb.worksheets if owns(ws.title)]
    if not own_sheets:
        return None
    for ws in own_sheets:
        wb.remove(ws)
    save_report_book(wb, path)
    return None


def _load_detached(path):
    """Книга з копії файлу в пам'яті. openpyxl тримає відкритий файл, доки
    живе книга (незакриті потоки zip), і тоді на Windows його не можна ні
    видалити, ні перезаписати. rich_text - щоб жирні мітки блоків "Що тут /
    Що робити" чужих аркушів не злилися в простий текст."""
    with open(path, "rb") as source:
        return load_workbook(io.BytesIO(source.read()), rich_text=True)


def _remove_file(path):
    if not os.path.exists(path):
        return
    try:
        os.remove(path)
    except PermissionError as e:
        raise PermissionError(
            f"Не вдалось оновити '{path}': файл зараз відкритий в іншій програмі "
            "(напр. Excel). Закрийте його та спробуйте ще раз."
        ) from e
