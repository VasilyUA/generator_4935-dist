"""БР "вхід вихід" - бойове розпорядження на переміщення особового складу на
позиції (100, 70, 170) і з них (зразок користувача - "№15 вхід вихід
дд.мм.рррр.docx"), витяг з нього і витяг з ЖБД до нього. Хто й куди
переміщується - content/entry_exit.py, завдання - з БЧС за день входу
(content/bchs_tasks.py), а для підрозділів без БЧС (таблиця "Кому ставиться
завдання") і начальника штабу - з колонки завдань ОБЛІК.xlsx,
увесь незмінний текст - аркуш "Вхід і вихід" книги налаштувань.

Файли: output/br/№N вхід вихід дд.мм.рррр.docx, output/extractbr/Витяг №N вхід
вихід дд.мм.рррр.docx, output/logwar/Витяг з ЖБД для БР - №N дд.мм.рррр вхід
вихід.docx. Без номера (колонка "Вхід/вихід бат №" порожня) - назва без "№N ",
а в тексті - "___"."""
import os
from datetime import timedelta

from docx import Document

from constants import (
    BCHS_KEEP_FILE_NAME, COMMANDER_TITLE, ENTRY_EXIT_PLACES, ENTRY_EXIT_RECIPIENTS, ENTRY_EXIT_STATUSES,
    ENTRY_EXIT_TEXTS, FULL_UNIT_BUT, HIGHER_COMMANDER_TITLE, INFORMATION_UNIT_DIR,
    NUMBER_OF_DOCUMENTS_BRS_ENTRY_EXIT, NUMBER_OF_DOCUMENTS_BRS_EVERY_DAY, OUTPUT_DIR_BR, OUTPUT_DIR_EXTRACT_BR,
    SEQUENCE, SEQUENCE_HIGHER_COMMANDER, SETTINGS_FILE_NAME, SHORT_UNIT_BATTALION, SHORT_UNIT_BRIGADE,
)
from content.br_helpers import find_higher_commander
from content.bchs_tasks import BchsDayTasks
from content.entry_exit import (
    ENTRY, EXIT, MOVE, date_text, fill, header_recipients, movement_texts, order_movements, plan_movements,
    recipient_rule, validate_texts,
)
from content.oblik_columns import row_task
from content.br_flags import always_in_br
from content.money_report_helpers import _is_not_paid_value, get_date_columns
from formatting.acquaintance_sheet import add_acquaintance_sheet
from formatting.docx_utils import (
    add_blank_paragraphs, add_body_paragraph, add_paragraph_with_style, add_recipients_preamble, add_section_heading,
    add_signature_block, add_titled_section, check_number_file_is_exist, generate_head_documents_br,
)
from generators.generate_extract_log_war_entry_exit import generate_extract_log_war_entry_exit
from utils.excel_reader import SHEET_KEY
from utils.logging_utils import print_green, print_purple

ENTRY_EXIT_FILE_LABEL = "вхід вихід"
_MISSING = "___"


def entry_exit_number(day):
    """Номер БР "вхід вихід" дня day (колонка "Вхід/вихід бат №") чи None."""
    return NUMBER_OF_DOCUMENTS_BRS_ENTRY_EXIT.get(date_text(day), {}).get("бат") or None


def document_values(day, city, coordinates):
    """Написи у фігурних дужках, спільні для всього БР дня day (номер, дата, КСП,
    номер БР бригади попереднього дня - той самий, що й у щоденному БР)."""
    return {
        "unit": f"{SHORT_UNIT_BATTALION} {SHORT_UNIT_BRIGADE}",
        "battalion": SHORT_UNIT_BATTALION,
        "battalion_full": FULL_UNIT_BUT,
        "brigade": SHORT_UNIT_BRIGADE,
        "number": entry_exit_number(day) or _MISSING,
        "date": date_text(day),
        "previous_date": date_text(day - timedelta(days=1)),
        "brigade_number": NUMBER_OF_DOCUMENTS_BRS_EVERY_DAY.get(date_text(day), {}).get("брг") or _MISSING,
        "city": city,
        "coordinates": coordinates,
    }


def generate_document_br_entry_exit(doc, day, paragraphs, values, higher_commander_data, commander_data=None,
                                    is_extract_br=False, texts=None, recipients=None):
    """Один документ: БР (is_extract_br=False) чи витяг з нього (з підписом
    начальника штабу "Згідно з оригіналом:", як у щоденного БР). recipients -
    (перший рядок шапки, підрозділи "КОМАНДИРУ ...") - лише ті, кому в цьому БР
    ставляться завдання (header_recipients); None - як у щоденного БР."""
    texts = ENTRY_EXIT_TEXTS if texts is None else texts
    if not is_extract_br:
        generate_head_documents_br(doc)
    add_recipients_preamble(doc, *(recipients or (None, None)))
    document = texts["EE_EXTRACT_DOCUMENT"] if is_extract_br else texts["EE_BR_DOCUMENT"]
    add_body_paragraph(doc, fill(texts["EE_TITLE"], {**values, "document": document}))
    add_blank_paragraphs(doc)
    for point in (1, 2, 3):
        heading = fill(texts.get(f"EE_POINT_{point}_HEADING", ""), values)
        if heading:  # порожній заголовок (пункт "Бойове завдання батальйону") - пункту немає
            add_titled_section(doc, heading, fill(texts.get(f"EE_POINT_{point}_TEXT", ""), values))
    add_section_heading(doc, fill(texts["EE_POINT_4_HEADING"], values))
    add_body_paragraph(doc, fill(texts["EE_POINT_4_INTRO"], values))
    for paragraph in paragraphs:
        add_body_paragraph(doc, paragraph)
    add_blank_paragraphs(doc)
    add_titled_section(doc, fill(texts["EE_POINT_5_HEADING"], values), fill(texts["EE_POINT_5_TEXT"], values), blanks=2)
    role = "ТВО командира" if higher_commander_data.get("ТВО", "") else "Командир"
    add_signature_block(doc, role, higher_commander_data)
    if is_extract_br:
        commander_data = commander_data or {}
        add_blank_paragraphs(doc, 2)
        add_paragraph_with_style(doc, "Згідно з оригіналом:")
        role = "ТВО начальника штабу - заступник командира" if commander_data.get("ТВО", "") else "Начальник штабу - заступник командира"
        add_signature_block(doc, role, commander_data)
    else:
        add_acquaintance_sheet(doc, date_text(day), entry_exit_number(day), *(recipients or (None, None)))
    prefix = check_number_file_is_exist(entry_exit_number(day))
    file_name = f"{'Витяг ' if is_extract_br else ''}{prefix}{ENTRY_EXIT_FILE_LABEL} {date_text(day)}.docx"
    doc.save(os.path.join(OUTPUT_DIR_EXTRACT_BR if is_extract_br else OUTPUT_DIR_BR, file_name))
    if not is_extract_br:  # витяг з БР завжди поруч зі своїм БР - у терміналі лише БР
        print_green(file_name)


def default_task_for():
    """task_for(рядок, день) для БР: з БЧС за день входу (теки
    resources/information_unit), а для підрозділів з "Завдання з БЧС" = Ні і
    начальника штабу - з колонки завдань ОБЛІК.xlsx (рішення користувача)."""
    bchs = BchsDayTasks(INFORMATION_UNIT_DIR, BCHS_KEEP_FILE_NAME)

    def task_for(row, day):
        if not recipient_rule(row, ENTRY_EXIT_RECIPIENTS, COMMANDER_TITLE)["from_bchs"]:
            return row_task(row)
        return bchs.task_for(row.get("ПІБ"), day)

    return task_for


def _stays_on_positions(row, value):
    """Людина зі списку "Завжди в БР" у день статусу невиплати лишається на позиціях."""
    return _is_not_paid_value(value) and always_in_br(row)


_ALPHABET = {letter: index for index, letter in enumerate("АБВГҐДЕЄЖЗИІЇЙКЛМНОПРСТУФХЦЧШЩЬЮЯ")}


def _alphabetical(text):
    """Ключ сортування за українською абеткою (у Unicode Є, І, Ї, Ґ стоять не на своїх місцях)."""
    return [(_ALPHABET.get(letter, len(_ALPHABET)), letter) for letter in str(text).upper()]


def _person(row):
    """ПІБ для повідомлення; рядок аркуша ПРИДАНІ - з назвою аркуша (шукати там)."""
    sheet = row.get(SHEET_KEY)
    return f"{row.get('ПІБ')} (аркуш «{sheet}»)" if sheet else str(row.get("ПІБ"))


def _days_text(days):
    return ", ".join(day.strftime("%d.%m") for day in sorted(set(days)))


def _by_person(pairs):
    """[(день, рядок)] -> ["ПІБ (аркуш ...) - дд.мм, дд.мм", ...]: спершу табель,
    потім ПРИДАНІ, у кожному - за абеткою."""
    days, sort_keys = {}, {}
    for day, row in pairs:
        person = _person(row)
        days.setdefault(person, []).append(day)
        sort_keys[person] = (bool(row.get(SHEET_KEY)), _alphabetical(row.get("ПІБ")))
    return [f"{person} - {_days_text(days[person])}" for person in sorted(days, key=sort_keys.get)]


def _count(number, one, few, many):
    """Число з іменником у потрібній формі: 1 особа, 2 особи, 5 осіб, 21 особа."""
    if number % 10 == 1 and number % 100 != 11:
        return f"{number} {one}"
    if 2 <= number % 10 <= 4 and not 12 <= number % 100 <= 14:
        return f"{number} {few}"
    return f"{number} {many}"


def _print_warnings(unknown, missing_tasks, doubtful, missing_numbers):
    """unknown - {статус: [(день D+1, рядок)]}, missing_tasks - [(день входу, рядок)]."""
    if unknown:
        print_purple(
            "БР «вхід вихід»: вихід з позицій у ці статуси не оформлено - їх немає в таблиці «Статуси» аркуша «Вхід і "
            "вихід» НАЛАШТУВАННЯ.xlsx (додайте рядок з текстом, якщо вихід потрібен). Хто й коли вибув:"
        )
        for status, pairs in sorted(unknown.items()):
            print_purple(f"  «{status}»:")
            for line in _by_person(pairs):
                print_purple(f"    {line}")
    if missing_tasks:
        people = _by_person(missing_tasks)
        paragraphs = _count(len(missing_tasks), "абзаці", "абзацах", "абзацах")
        print_purple(
            f"БР «вхід вихід»: без завдання {_count(len(people), 'особа', 'особи', 'осіб')} («___» у {paragraphs}) - "
            "впишіть у БЧС чи ОБЛІК.xlsx і згенеруйте ще раз. Дні входу:"
        )
        for line in people:
            print_purple(f"  {line}")
    if doubtful:
        print_purple(
            "БР «вхід вихід»: перевірте родовий відмінок цих слів ПІБ у Word - їх немає в словнику, програма "
            "відмінила їх за правилами: " + ", ".join(sorted(doubtful)) + "."
        )
    if missing_numbers:
        print_purple(
            "БР «вхід вихід»: немає номера (аркуш «Номери документів», колонка «Вхід/вихід бат №») за "
            + ", ".join(missing_numbers) + " - у документах «___», у назвах файлів - без номера."
        )


class EntryExitDocuments:
    """БР "вхід вихід" місяця по днях - щоб у терміналі вони йшли в загальному
    порядку документів дня (process_generate_br.py): generate_day(дата) - БР і
    витяг з нього, якщо цього дня є переміщення, і витяг з ЖБД (пункти 4-5 -
    сьогоднішнє БР, пункт 6 - учорашнє); finish() - решта днів, підсумок і
    попередження. rows_with_data - рядки ОБЛІК (уже без СЗЧ цього місяця й
    разом з приданими, як для щоденних БР); task_for(рядок, день) -
    завдання людини на день входу (default_task_for)."""

    def __init__(self, rows_with_data, column_names_personel, rows_with_tvo_data, city, coordinates, task_for):
        self.rows, self.tvo = rows_with_data, rows_with_tvo_data
        self.city, self.coordinates, self.task_for = city, coordinates, task_for
        self.by_date, self.unknown = plan_movements(
            rows_with_data, get_date_columns(column_names_personel), ENTRY_EXIT_STATUSES,
            HIGHER_COMMANDER_TITLE, stays_on_positions=_stays_on_positions,
        )
        if self.by_date:
            validate_texts(ENTRY_EXIT_TEXTS, ENTRY_EXIT_PLACES, SETTINGS_FILE_NAME)
        # Витяг з ЖБД - за кожен день БР (пункти 4, 5) і за наступний (пункт 6 - виконано).
        self.log_days = set(self.by_date) | {day + timedelta(days=1) for day in self.by_date}
        self.issued, self.logged = {}, set()
        self.missing_tasks, self.doubtful = [], set()
        self.counts = {ENTRY: 0, MOVE: 0, EXIT: 0}

    def _issue(self, day):
        built = []
        recipients = header_recipients(self.by_date[day], ENTRY_EXIT_RECIPIENTS, COMMANDER_TITLE,
                                       SEQUENCE_HIGHER_COMMANDER, SEQUENCE)
        for movement in order_movements(self.by_date[day], SEQUENCE):
            texts = movement_texts(movement, ENTRY_EXIT_TEXTS, ENTRY_EXIT_PLACES, SEQUENCE, self.task_for,
                                   ENTRY_EXIT_RECIPIENTS, COMMANDER_TITLE)
            built.append(texts)
            self.counts[movement.kind] += 1
            self.doubtful.update(texts["doubtful"])
            if texts["task_missing"]:
                self.missing_tasks.append((movement.next_date, movement.row))
        self.issued[day] = {"values": document_values(day, self.city, self.coordinates),
                            "paragraphs": [item["br"] for item in built], "lines": [item["log"] for item in built]}
        higher_commander_data = find_higher_commander(self.tvo, self.rows, HIGHER_COMMANDER_TITLE, day)
        commander_data = find_higher_commander(self.tvo, self.rows, COMMANDER_TITLE, day)
        for is_extract_br in (False, True):
            generate_document_br_entry_exit(Document(), day, self.issued[day]["paragraphs"], self.issued[day]["values"],
                                            higher_commander_data, commander_data, is_extract_br, recipients=recipients)

    def _log(self, log_day):
        previous_day = log_day - timedelta(days=1)
        previous = None
        if previous_day in self.issued:
            previous = {
                "values": {**self.issued[previous_day]["values"], "date": date_text(log_day),
                           "order_number": self.issued[previous_day]["values"]["number"],
                           "order_date": date_text(previous_day)},
                "lines": self.issued[previous_day]["lines"],
            }
        today = self.issued.get(log_day)
        number = entry_exit_number(log_day) if today else entry_exit_number(previous_day)
        commander_data = find_higher_commander(self.tvo, self.rows, COMMANDER_TITLE, log_day)
        generate_extract_log_war_entry_exit(Document(), date_text(log_day), commander_data, ENTRY_EXIT_TEXTS, number,
                                            today, previous)
        self.logged.add(log_day)

    def generate_before(self, day):
        """Документи днів, раніших за day (останній день попереднього місяця - БР
        від 31.10 у запуску за листопад), - перед документами першого дня."""
        for earlier in sorted(day_ for day_ in set(self.by_date) | self.log_days if day_ < day):
            self.generate_day(earlier)

    def generate_day(self, day):
        """Документи дня day: БР і витяг з нього, потім витяг з ЖБД."""
        previous_day = day - timedelta(days=1)
        if previous_day in self.by_date and previous_day not in self.issued:
            self._issue(previous_day)  # пункт 6 витягу з ЖБД - про вчорашнє БР
        if day in self.by_date and day not in self.issued:
            self._issue(day)
        if day in self.log_days and day not in self.logged:
            self._log(day)

    def finish(self):
        """Дні, яких ще не було, підсумок і попередження. Повертає кількість БР."""
        for day in sorted(self.log_days - self.logged):
            self.generate_day(day)
        if not self.by_date:
            print_purple("БР «вхід вихід»: за ОБЛІК.xlsx цього місяця ніхто не заходив на позиції й не виходив з них.")
            _print_warnings(self.unknown, [], set(), [])
            return 0
        print_green(
            f"БР «вхід вихід»: {len(self.issued)} розпоряджень - вхід {self.counts[ENTRY]}, переміщення між позиціями "
            f"{self.counts[MOVE]}, вихід {self.counts[EXIT]}."
        )
        missing_numbers = [date_text(day) for day in sorted(self.issued) if not entry_exit_number(day)]
        _print_warnings(self.unknown, self.missing_tasks, self.doubtful, missing_numbers)
        return len(self.issued)


def generate_entry_exit_documents(rows_with_data, column_names_personel, rows_with_tvo_data, city, coordinates,
                                  task_for):
    """Усі БР "вхід вихід" місяця, витяги з них і витяги з ЖБД - день за днем
    (EntryExitDocuments). Повертає кількість БР."""
    return EntryExitDocuments(rows_with_data, column_names_personel, rows_with_tvo_data, city, coordinates,
                              task_for).finish()
