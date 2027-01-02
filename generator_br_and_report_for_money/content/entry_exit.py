"""БР "вхід вихід" - переміщення особового складу на позиції (100, 70, 170) і з
них. Чиста логіка відбору (без файлів і документів): хто, коли, звідки й
куди переміщується за ОБЛІК.xlsx, і тексти абзаців з книги налаштувань.

Правила (рішення користувача), для кожної пари днів D -> D+1 (D+1 - день
обраного місяця; D може бути й останнім днем попереднього місяця):
- інший статус -> 100/70/170 - ВХІД: "з району зосередження" (чи "Звідки при
  вході" статусу, напр. ВСПД - свого підрозділу) на позицію D+1, завдання - з
  БЧС за день входу (D+1);
- 100/70/170 -> інше з 100/70/170 - ПЕРЕМІЩЕННЯ: з позиції D на позицію D+1,
  завдання з БЧС;
- 100/70/170 -> статус з текстом у таблиці "Статуси" - ВИХІД: з позиції D,
  куди й навіщо - текст статусу (БЧС не читається);
- статус з "Вхід з цього статусу" = Ні (СЗЧ, полон ...) -> 100/70/170 і
  100/70/170 -> статус без тексту - нічого (неможливо передбачити);
- 100/70/170 -> статус, якого в таблиці немає, - нічого, але жовтим
  повідомленням (можна дописати рядок);
- порожня клітинка будь-якого з двох днів - нічого.
БР датується D, виконати - до EE_ENTRY_TIME (вхід, переміщення) чи EE_EXIT_TIME
(вихід) дня D+1. Бойові значення - рівно 100, 70, 170: "100_БПШП" - це статус
БПШП.

Кому ставиться завдання (таблиця "Кому ставиться завдання"): "Командиру
<підрозділ>" організувати переміщення людини; для підрозділу з іншим
звертанням (напр. "Начальнику штабу") - воно; для підрозділу "напряму" і для
самого начальника штабу - абзац звернений до людини ("Капітану ПЕТРЕНКУ ...
переміститися ..."). Завдання з колонки ОБЛІК.xlsx, а не з БЧС, - для
підрозділів з "Завдання з БЧС" = Ні і для начальника штабу."""
import math
import re
from dataclasses import dataclass, field
from datetime import timedelta

from utils import settings_book as sb
from utils.project_settings import (
    ENTRY_EXIT_BOOK_SHEET, ENTRY_EXIT_COMBAT_VALUES, ENTRY_EXIT_OPTIONAL_TEXTS, ENTRY_EXIT_OTHER_PLACE,
    ENTRY_EXIT_PLACES_SHEET, ENTRY_EXIT_TEXT_SETTINGS, ENTRY_EXIT_TEXTS_SHEET, entry_exit_status_key, section_key,
)

ENTRY = "entry"
MOVE = "move"
EXIT = "exit"

# Написи у фігурних дужках, які програма підставляє в тексти аркуша "Вхід і вихід".
PLACEHOLDERS = frozenset({
    "document", "unit", "battalion", "battalion_full", "brigade", "number", "date", "previous_date",
    "brigade_number", "city", "coordinates", "subdivision", "deadline", "person", "from", "to", "task",
    "status_text", "order_number", "order_date", "addressee", "recipient",
})
_PLACEHOLDER_RE = re.compile(r"\{([^{}]*)\}")
_DATE_FORMAT = "%d.%m.%Y"


@dataclass
class Movement:
    """Переміщення однієї людини: БР датується date (D), виконати - next_date (D+1)."""
    date: object
    next_date: object
    kind: str
    row: dict
    from_key: str
    to_key: str = ""
    status: dict = None
    order: tuple = field(default=(), compare=False)
    # Вхід: статус, з якого людина виходить на позиції (його "Звідки при вході").
    from_status: dict = None


def is_blank(value):
    return value is None or (isinstance(value, float) and math.isnan(value)) or (isinstance(value, str) and not value.strip())


def combat_key(value):
    """"100"/"70"/"170" для бойового значення клітинки дня, інакше None."""
    if isinstance(value, bool) or is_blank(value):
        return None
    if isinstance(value, (int, float)):
        text = str(int(value)) if float(value).is_integer() else str(value)
    elif isinstance(value, str):
        text = value.strip()
    else:
        return None
    return text if text in ENTRY_EXIT_COMBAT_VALUES else None


def _cell_text(value):
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return " ".join(str(value).split())


def find_status(value, statuses):
    """(рядок таблиці "Статуси" чи None, статус текстом) для значення клітинки:
    спершу як є, потім частина після/до числа ("100_БПШП" - БПШП, "РТГр_30" - РТГр)."""
    text = _cell_text(value)
    candidates = [text]
    for pattern, group in ((r"\d+_(.+)", 1), (r"(.+)_\d+", 1)):
        match = re.fullmatch(pattern, text)
        if match:
            candidates.append(match.group(group))
    for candidate in candidates:
        found = statuses.get(entry_exit_status_key(candidate))
        if found is not None:
            return found, text
    return None, text


def pib_key(pib):
    """ПІБ для зіставлення (ОБЛІК, БЧС): регістр, пробіли й апостроф не важать."""
    if not isinstance(pib, str):
        return ""
    return " ".join(re.sub(r"[’ʼ'`]", "", pib).split()).upper()


def _day_values(row, raw_values, stays_on_positions):
    """Значення днів рядка; для людини, яка в день статусу невиплати лишається на
    позиціях (stays_on_positions(row, значення)), такий день - як останній
    бойовий перед ним (100/70/170): ні входу, ні виходу через нього."""
    if stays_on_positions is None:
        return raw_values
    values, last_combat = [], None
    for value in raw_values:
        if combat_key(value):
            last_combat = value
        elif last_combat is not None and stays_on_positions(row, value):
            value = last_combat
        values.append(value)
    return values


def plan_movements(rows, date_columns, statuses, signer_position=None, stays_on_positions=None):
    """({дата БР D: [Movement, ...]}, {статус без рядка в таблиці: [(дата D+1, рядок), ...]}).

    rows - рядки ОБЛІК.xlsx (ключі днів - date_columns), date_columns - дні
    обраного місяця по порядку. День перед ними (31.10 у запуску за листопад)
    теж береться з рядків: у date_columns його немає, але user_input.py читає
    його разом з ними (read_datafile, reference_day), і БР від 31.10 складається
    саме тут. statuses - constants.ENTRY_EXIT_STATUSES;
    signer_position - посада командира, який підписує БР (його рядок пропускається,
    як і в щоденному БР); stays_on_positions(рядок, значення) - чи людина в цей
    день лишається там, де була (список "Завжди в БР" - content/br_flags.py)."""
    by_date, unknown = {}, {}
    columns = sorted(date_columns)
    days = [*(day - timedelta(days=1) for day in columns[:1]), *columns]
    for row_index, row in enumerate(rows):
        if signer_position and row.get("ПОСАДА") == signer_position:
            continue
        values = _day_values(row, [row.get(day) for day in days], stays_on_positions)
        for index, next_day in enumerate(columns):
            day = days[index]
            movement = _classify(day, next_day, values[index], values[index + 1], row, statuses, unknown)
            if movement is not None:
                movement.order = (row_index,)
                by_date.setdefault(day, []).append(movement)
    return by_date, unknown


def _classify(day, next_day, value, next_value, row, statuses, unknown):
    if is_blank(value) or is_blank(next_value):
        return None
    current, upcoming = combat_key(value), combat_key(next_value)
    if current and upcoming:
        if current == upcoming:
            return None
        return Movement(day, next_day, MOVE, row, current, upcoming)
    if upcoming:
        status, _text = find_status(value, statuses)
        if status is not None and not status["entry"]:
            return None
        return Movement(day, next_day, ENTRY, row, ENTRY_EXIT_OTHER_PLACE, upcoming, from_status=status)
    if current:
        status, text = find_status(next_value, statuses)
        if status is None:
            unknown.setdefault(text, []).append((next_day, row))
            return None
        if not status["br_text"]:
            return None
        return Movement(day, next_day, EXIT, row, current, status=status)
    return None


def order_movements(movements, sequence):
    """Порядок абзаців: підрозділи - як у таблиці "Підрозділи" (решта - після них),
    у підрозділі спершу вхід і переміщення, потім вихід, далі - порядок рядків ОБЛІК."""
    positions = {section_key(name): index for index, name in enumerate(sequence)}

    def sort_key(movement):
        subdivision = section_key(movement.row.get("ПІДРОЗДІЛ") or "")
        return (positions.get(subdivision, len(positions)), movement.kind == EXIT, movement.order)

    return sorted(movements, key=sort_key)


def subdivision_name(row, sequence):
    """Назва підрозділу для "Командиру ...": як у таблиці "Підрозділи", якщо є, інакше - з ОБЛІК."""
    raw = row.get("ПІДРОЗДІЛ")
    raw = "" if is_blank(raw) else " ".join(str(raw).split())
    key = section_key(raw)
    return next((name for name in sequence if section_key(name) == key), raw)


def date_text(value):
    return value.strftime(_DATE_FORMAT)


# ---------------------------------------------------------------- тексти з книги


def _text_label(key):
    setting = next((item for item in ENTRY_EXIT_TEXT_SETTINGS if item.key == key), None)
    return f"«{setting.label}» ({key})" if setting and setting.label else key


def validate_texts(texts, places, settings_path=sb.SETTINGS_FILE_NAME):
    """Перевірка таблиць аркуша "Вхід і вихід" перед генерацією: кожен текст
    заповнено, написи у фігурних дужках - відомі, у таблиці "Місця" є рядки
    100, 70, 170 і "інший статус". Помилка - зупинка з поясненням, де
    виправити (sb.stop)."""
    problems = []
    where = sb.table_label(ENTRY_EXIT_BOOK_SHEET, ENTRY_EXIT_TEXTS_SHEET)
    for setting in ENTRY_EXIT_TEXT_SETTINGS:
        text = texts.get(setting.key, "")
        if not str(text).strip():
            if setting.key not in ENTRY_EXIT_OPTIONAL_TEXTS:
                problems.append(f'{where}: текст {_text_label(setting.key)} порожній (або рядка немає).')
            continue
        unknown = sorted({name for name in _PLACEHOLDER_RE.findall(text) if name not in PLACEHOLDERS})
        if unknown:
            problems.append(f"{where}: у тексті {_text_label(setting.key)} невідомий напис "
                            + ", ".join(f"{{{name}}}" for name in unknown) + ".")
    places_where = sb.table_label(ENTRY_EXIT_BOOK_SHEET, ENTRY_EXIT_PLACES_SHEET)
    for key in (*ENTRY_EXIT_COMBAT_VALUES, ENTRY_EXIT_OTHER_PLACE):
        place = places.get(entry_exit_status_key(key))
        if place is None or not place.get("from"):
            problems.append(f'{places_where}: немає рядка «{key}» (колонка «Звідки»).')
        elif key != ENTRY_EXIT_OTHER_PLACE and not place.get("to"):
            problems.append(f'{places_where}: у рядку «{key}» порожня колонка «Куди».')
    if problems:
        raise sb.stop(
            "БР «вхід вихід» не створено - у книзі налаштувань помилка:\n" + "\n".join(problems),
            sb.fix_in_book_steps(settings_path),
        )


def fill(template, values):
    """Шаблон з книги з підставленими написами у фігурних дужках (лише
    відомими - validate_texts; решта тексту - як є, без str.format, тож
    фігурні дужки в самому тексті нічого не ламають)."""
    return _PLACEHOLDER_RE.sub(lambda match: str(values.get(match.group(1), match.group(0))), template).strip()


# ---------------------------------------------------------------- абзаци


_UNTIL_FURTHER_ORDER_RE = re.compile(r"[\s,;.]*до\s+окремого\s+розпорядження[\s,;.]*$", re.IGNORECASE)
DEFAULT_RULE = {"addressee": "", "direct": False, "from_bchs": True}
_CHIEF_OF_STAFF_RULE = {"addressee": "", "direct": True, "from_bchs": False}


def _task_text(task):
    """Завдання з БЧС усередині речення ("... із завданням здійснювати оборону
    ..., до окремого розпорядження."): без крапки чи крапки з комою в кінці і
    без власного "до окремого розпорядження" (його додає сам абзац - інакше
    двічі), перше слово - з малої літери (як у зразку користувача), крім
    абревіатур ("КСП ...")."""
    text = " ".join(str(task).split())
    text = _UNTIL_FURTHER_ORDER_RE.sub("", text).rstrip(" .;,")
    first_word = text.split(" ", 1)[0]
    if first_word[:1].isupper() and not first_word[:2].isupper():
        text = text[:1].lower() + text[1:]
    return text


def recipient_rule(row, recipients, chief_of_staff_position=None):
    """{"addressee", "direct", "from_bchs"} - кому ставиться завдання людині рядка:
    сам начальник штабу - напряму й з ОБЛІК.xlsx; далі - таблиця "Кому
    ставиться завдання" за підрозділом; решта - DEFAULT_RULE."""
    position = " ".join(str(row.get("ПОСАДА") or "").split()).casefold()
    if chief_of_staff_position and position == " ".join(str(chief_of_staff_position).split()).casefold():
        return _CHIEF_OF_STAFF_RULE
    raw = row.get("ПІДРОЗДІЛ")
    return (recipients or {}).get(section_key("" if is_blank(raw) else str(raw)), DEFAULT_RULE)


_LOWERCASE_WORDS = {"з", "із", "зі", "у", "в", "на", "по", "та", "і", "й", "до"}


def initials(text):
    """Перші літери слів посади чи звертання - так записано скорочення в
    "Адресати БР (заступники)" аркуша "Загальні": "Заступник командира
    батальйону з озброєння" - "ЗКБзО", "Начальник штабу-заступник командира
    батальйону" - "НШ-ЗКБ", "Головний сержант" - "ГС"."""
    words = []
    for word in str(text or "").split():
        pieces = []
        for piece in word.split("-"):
            letters = [char for char in piece if char.isalpha()]
            if letters:
                pieces.append(letters[0].lower() if piece.lower() in _LOWERCASE_WORDS else letters[0].upper())
        if pieces:
            words.append("-".join(pieces))
    return "".join(words)


def _matching_abbreviation(text, abbreviations, prefix=False):
    """Скорочення з abbreviations, що відповідає першим літерам text (prefix -
    ще й "НШ" для "НШ-ЗКБ": звертання "Начальнику штабу" коротше за посаду)."""
    wanted = initials(text).casefold()
    if not wanted:
        return None
    for abbreviation in abbreviations:
        key = "".join(str(abbreviation).split()).casefold()
        if key == wanted or (prefix and key.startswith(wanted + "-")):
            return abbreviation
    return None


def header_recipients(movements, recipients, chief_of_staff_position, higher_commanders, sequence):
    """(перший рядок шапки, підрозділи рядка "КОМАНДИРУ ...") БР "вхід вихід" -
    лише ті, кому в ньому ставляться завдання (рішення користувача):
    "Командиру <підрозділ>" - підрозділ (у порядку таблиці "Підрозділи", решта -
    після них); інше звертання (напр. "Начальнику штабу") і завдання напряму
    людині - скорочення з higher_commanders (constants.SEQUENCE_HIGHER_COMMANDER)
    за першими літерами звертання чи посади людини (initials); не знайшлось -
    нікого. Порядок першого рядка - як у higher_commanders."""
    chosen, subdivisions = set(), []
    for movement in movements:
        row = movement.row
        rule = recipient_rule(row, recipients, chief_of_staff_position)
        if rule["direct"]:
            found = _matching_abbreviation(row.get("ПОСАДА"), higher_commanders)
        elif rule["addressee"]:
            found = _matching_abbreviation(rule["addressee"], higher_commanders, prefix=True)
        else:
            name = subdivision_name(row, sequence)
            if name and name not in subdivisions:
                subdivisions.append(name)
            continue
        if found is not None:
            chosen.add(found)
    positions = {name: index for index, name in enumerate(sequence)}
    subdivisions.sort(key=lambda name: positions.get(name, len(positions)))
    return [abbreviation for abbreviation in higher_commanders if abbreviation in chosen], subdivisions


def _capitalized(text):
    return text[:1].upper() + text[1:]


def movement_texts(movement, texts, places, sequence, task_for, recipients=None, chief_of_staff_position=None):
    """Абзац БР ("br") і рядок пункту 6 витягу з ЖБД ("log") для переміщення,
    а також сумнівні слова ПІБ ("doubtful") і чи бракує завдання ("task_missing").
    task_for(рядок, день) - завдання людини на день входу (БЧС чи колонка
    ОБЛІК.xlsx) чи None; recipients - таблиця "Кому ставиться завдання"
    (constants.ENTRY_EXIT_RECIPIENTS), chief_of_staff_position - посада
    начальника штабу (йому завдання напряму)."""
    from content.name_declension import dative_person, genitive_person

    row = movement.row
    rank = row.get("ЗВАННЯ") if not is_blank(row.get("ЗВАННЯ")) else ""
    person, doubtful = genitive_person(rank, row.get("ПІБ"))
    rule = recipient_rule(row, recipients, chief_of_staff_position)
    subdivision = subdivision_name(row, sequence)
    from_text = places[entry_exit_status_key(movement.from_key)]["from"]
    if movement.kind == ENTRY and movement.from_status and movement.from_status.get("from_text"):
        from_text = movement.from_status["from_text"]
    values = {
        "subdivision": subdivision,
        "person": person,
        "from": from_text,
        "addressee": rule["addressee"] or f"Командиру {subdivision}",
        "recipient": dative_person(rank, row.get("ПІБ"))[0] if rule["direct"] else "",
    }
    prefix = "EE_DIRECT_" if rule["direct"] else "EE_"

    def paragraph(kind):
        text = fill(texts[f"{prefix}{kind}_PARAGRAPH"], values)
        return _capitalized(text) if rule["direct"] else text

    if movement.kind == EXIT:
        values["deadline"] = f"{texts['EE_EXIT_TIME']} {date_text(movement.next_date)}"
        values["status_text"] = movement.status["br_text"]
        return {
            "br": paragraph("EXIT"),
            "log": fill(texts["EE_LOG_EXIT_LINE"], {**values, "status_text": movement.status["extract_text"]}),
            "doubtful": doubtful, "task_missing": False,
        }
    task = task_for(row, movement.next_date)
    task = _task_text(task) if task else ""
    values.update(
        deadline=f"{texts['EE_ENTRY_TIME']} {date_text(movement.next_date)}",
        to=places[entry_exit_status_key(movement.to_key)]["to"],
        task=task or "___",
    )
    return {
        "br": paragraph("ENTRY"),
        "log": fill(texts["EE_LOG_ENTRY_LINE"], values),
        "doubtful": doubtful, "task_missing": not task,
    }
