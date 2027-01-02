"""Хто обіймає посади з таблиці "Хто ознайомлюється" книги налаштувань (аркуш
"Доведення") у день документа - штатний, ТВО чи нікого (рішення користувача;
колись - аркуш "ТВО" ОБЛІК.xlsx).

Рядок без позначки в колонці "ТВО" - штатний. "ТВО" = Так - ТВО на цю
скорочену посаду: діє, коли штатного на посаді немає - рядка штатного немає
(для командира батальйону й начальника штабу - ще й людини з цією посадою в
ОБЛІК.xlsx), штатного немає в ОБЛІК.xlsx, його клітинка дня в ОБЛІК.xlsx не з
таблиці "Коли діє ТВО" (відпустка, відрядження, шпиталь ...) чи він сам цього
дня ТВО вищої посади. ТВО діє, якщо сам у РВЗ (його немає в ОБЛІК.xlsx - теж
діє) і не зайнятий на іншій посаді; кілька ТВО - перший такий у таблиці.
"ТВО" = Ні - рядок вимкнено: лишається в таблиці на наступний раз, але не
враховується.

Посади розбираються від вищої: командир батальйону, начальник штабу, далі
"Адресати БР (заступники)", підрозділи й решта таблиці. Хто став ТВО вищої
посади (напр. ЗКБ - ТВО командира батальйону), того цього дня на своїй посаді
заміняє її ТВО. Такого ТВО немає - людина виконує обов'язки обох посад
(Officials.combining, рішення користувача 26.12.2026): її посада лишається в
шапці БР і в завданнях ЗАВДАННЯ, а в аркуші доведення того, хто підписує БР
(ТВО командира батальйону), немає - документ і так від його імені. Заступника,
на чиїй посаді нікого (штатний не в РВЗ, ТВО немає), немає в шапці БР, у
завданнях ЗАВДАННЯ й в аркуші доведення (рішення користувача: завдання такій
посаді поставити не можна).

Командир батальйону й начальник штабу (підписують БР, рапорт командира/ТВО) -
скорочені посади КБ і НШ-ЗКБ (перші літери посад "Посада командира батальйону"
і "Посада начальника штабу" аркуша "Загальні" - content/entry_exit.initials).
Їхні дні ТВО - рядки у вигляді колишнього аркуша "ТВО" (Officials.tvo_rows) для
content/br_helpers.find_higher_commander і рапорту командира/ТВО."""
import math
from contextlib import contextmanager
from datetime import date, datetime

from content.entry_exit import initials, pib_key
from utils.date_utils import to_date

# Межі періоду ТВО, що виходить за дні ОБЛІК.xlsx (посада без штатного чи
# штатного немає вже в перший / ще в останній день) - для "Start <= день <= End":
# напр. рапорт, підписаний після кінця місяця, підписує той, хто був в останній день.
BEGINNING = datetime(1900, 1, 1)
FOREVER = datetime(9999, 12, 31)
NOT_IN_OBLIK = "немає в ОБЛІК.xlsx"


def _key(text):
    return "".join(str(text or "").split()).casefold()


def _as_date(value):
    """date з date, datetime (і pandas.Timestamp) чи рядка "дд.мм.рррр"."""
    if not isinstance(value, date):
        value = to_date(value)
    return value.date() if isinstance(value, datetime) else value


def status_key(value):
    """Значення клітинки дня для порівняння: 100.0 і "100" - те саме; регістр,
    пробіли й крапка в кінці не важать; порожня клітинка (None чи NaN - так
    pandas читає порожню) - ""."""
    if value is None or (isinstance(value, float) and math.isnan(value)):
        return ""
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    return "".join(str(value).split()).rstrip(".").casefold()


def is_acting(person):
    """Рядок ТВО ("ТВО" = Так), а не штатна посадова особа."""
    return person.get("tvo") is True


def _spans(days_with_values):
    """[(перший день, останній день, значення), ...] - підряд ідучі дні з тим
    самим значенням (None - день пропускається)."""
    spans = []
    for day, value in days_with_values:
        if value is None:
            continue
        if spans and spans[-1][2] == value and (day - spans[-1][1]).days == 1:
            spans[-1] = (spans[-1][0], day, value)
        else:
            spans.append((day, day, value))
    return spans


class _Day:
    """Розбір посад одного дня: holders - {_key(посада): [хто на ній]}; acting -
    {pib_key: посада, на якій людина цього дня ТВО}; staff - {pib_key: посада,
    на якій людина цього дня як штатний}; combined - {_key(посада): [штатні, які
    цього дня ТВО вищої посади, а замість них нікого]}."""

    def __init__(self):
        self.holders, self.acting, self.staff, self.combined = {}, {}, {}, {}


class Officials:
    """Штатні й ТВО таблиці "Хто ознайомлюється" за днями ОБЛІК.xlsx."""

    def __init__(self, people, oblik_rows=None, date_columns=(), present_statuses=(), titles=(), order=()):
        """people - рядки таблиці ({"short", "position", "rank", "pib", "tvo"});
        oblik_rows - рядки ОБЛІК.xlsx (None - ОБЛІК невідомий: усі на місці, ТВО
        діє лише на посаді без штатного); date_columns - дні ОБЛІК.xlsx (ключі
        днів у рядках); present_statuses - значення клітинки дня, при яких
        людина в РВЗ; titles - посади командира батальйону й начальника штабу в
        ОБЛІК.xlsx; order - скорочені посади від вищої (заступники, підрозділи)."""
        self.people = [person for person in people if person.get("tvo") is not False]
        self._known = oblik_rows is not None
        rows = list(oblik_rows or [])
        self._by_pib = {}
        for row in rows:
            self._by_pib.setdefault(pib_key(row.get("ПІБ")), row)
        self._titles = {_key(initials(title)): title for title in titles if title}
        self._title_rows = {short: [row for row in rows if row.get("ПОСАДА") == title]
                            for short, title in self._titles.items()}
        self._days = sorted({_as_date(column): column for column in date_columns}.items())
        self._present = {status_key(status) for status in present_statuses}
        names = {}
        for short in [*(person.get("short") for person in self.people), *(initials(t) for t in titles if t), *order]:
            names.setdefault(_key(short), short)
        # Від вищої посади: командир батальйону, начальник штабу, order, решта таблиці.
        keys = [*self._titles, *(_key(short) for short in order), *(_key(p.get("short")) for p in self.people)]
        self._order = [names[key] for key in dict.fromkeys(key for key in keys if key)]
        self._resolved = {}

    # ------------------------------------------------------------ таблиця

    def _same(self, short):
        return [person for person in self.people if _key(person.get("short")) == _key(short)]

    def staff(self, short):
        """Штатні посади short з таблиці (без вимкнених)."""
        return [person for person in self._same(short) if not is_acting(person)]

    def acting_candidates(self, short):
        """ТВО посади short з таблиці ("ТВО" = Так), у порядку таблиці."""
        return [person for person in self._same(short) if is_acting(person)]

    def known_shorts(self):
        """Скорочені посади, для яких у таблиці є хтось (крім вимкнених рядків)."""
        return {_key(person.get("short")) for person in self.people}

    def _staff_people(self, short):
        """Штатні посади short: з таблиці, а для КБ і НШ-ЗКБ - ще й люди з цією
        посадою в ОБЛІК.xlsx (у вигляді рядка таблиці)."""
        people = list(self.staff(short))
        seen = {pib_key(person.get("pib")) for person in people}
        for row in self._title_rows.get(_key(short), []):
            if pib_key(row.get("ПІБ")) not in seen:
                seen.add(pib_key(row.get("ПІБ")))
                people.append({"short": short, "position": row.get("ПОСАДА") or "", "rank": row.get("ЗВАННЯ") or "",
                               "pib": row.get("ПІБ") or "", "tvo": None})
        return people

    def is_title(self, short):
        """Чи short - посада командира батальйону чи начальника штабу (підписують БР)."""
        return _key(short) in self._titles

    def _staff_unknown(self, short):
        """Без ОБЛІК.xlsx штатного КБ чи НШ-ЗКБ не видно (він в ОБЛІК) - вважаємо, що він є."""
        return not self._known and _key(short) in self._titles and not self.staff(short)

    def own_positions(self, person):
        """Штатні посади людини person у таблиці (скорочено), напр. ["ЗКБ"]."""
        pib = pib_key(person.get("pib"))
        return [p.get("short") for p in self.people if not is_acting(p) and pib_key(p.get("pib")) == pib]

    # ------------------------------------------------------------ ОБЛІК

    def _value(self, row, day):
        """Клітинка дня day рядка row; день поза ОБЛІК.xlsx - найближчий день ОБЛІК."""
        if not self._days:
            return None
        if day <= self._days[0][0]:
            return row.get(self._days[0][1])
        if day >= self._days[-1][0]:
            return row.get(self._days[-1][1])
        column = dict(self._days).get(day)
        return row.get(column) if column is not None else None

    def _status(self, person, day):
        """(у РВЗ?, чому ні) людини person у день day (date чи None - день невідомий):
        порожня клітинка - у РВЗ; людини немає в ОБЛІК.xlsx - штатний ні (NOT_IN_OBLIK),
        ТВО так (його вписано свідомо)."""
        if day is None or not self._known:
            return True, ""
        row = self._by_pib.get(pib_key(person.get("pib")))
        if row is None:
            return is_acting(person), NOT_IN_OBLIK
        value = self._value(row, day)
        key = status_key(value)
        return key == "" or key in self._present, (str(value).strip() if key else "")

    def missing_in_oblik(self):
        """Люди таблиці (штатні й ТВО), яких немає в ОБЛІК.xlsx."""
        if not self._known:
            return []
        return [person for person in self.people if pib_key(person.get("pib")) not in self._by_pib]

    # ------------------------------------------------------------ день

    def _day_key(self, day):
        return None if day is None or not self._known else _as_date(day)

    def _resolve(self, day):
        """_Day на день day: посади від вищої - спершу штатні в РВЗ (крім тих,
        хто вже ТВО вищої посади), немає жодного - перший ТВО в РВЗ, не зайнятий
        на іншій посаді; немає й ТВО - штатний, який став ТВО вищої посади,
        виконує обов'язки обох (combined)."""
        key = self._day_key(day)
        if key in self._resolved:
            return self._resolved[key]
        result = _Day()
        for short in self._order:
            chosen = [person for person in self._staff_people(short)
                      if pib_key(person.get("pib")) not in result.acting and self._status(person, key)[0]]
            for person in chosen:
                result.staff.setdefault(pib_key(person.get("pib")), short)
            if not chosen and not self._staff_unknown(short):
                for person in self.acting_candidates(short):
                    pib = pib_key(person.get("pib"))
                    if pib not in result.acting and pib not in result.staff and self._status(person, key)[0]:
                        chosen = [person]
                        result.acting[pib] = short
                        break
            if not chosen:
                combined = [person for person in self._staff_people(short) if pib_key(person.get("pib")) in result.acting]
                if combined:
                    result.combined[_key(short)] = combined
            result.holders[_key(short)] = chosen
        self._resolved[key] = result
        return result

    def on(self, short, day=None):
        """Хто на посаді short у день day (None - день невідомий): штатні в РВЗ,
        інакше ТВО, що діє; [] - нікого (чи штатний - ТВО вищої посади: combining)."""
        return list(self._resolve(day).holders.get(_key(short), []))

    def combining(self, short, day=None):
        """Штатні посади short, які в день day - ТВО вищої посади, а замість них
        нікого: виконують обов'язки обох посад."""
        return list(self._resolve(day).combined.get(_key(short), []))

    def signs_orders(self, person, day=None):
        """Чи person у день day - ТВО командира батальйону (підписує БР)."""
        acting = self._resolve(day).acting.get(pib_key(person.get("pib")))
        return acting is not None and _key(acting) == next(iter(self._titles), None)

    def is_vacant(self, short, day=None):
        """Чи нікого на посаді short у день day (штатного КБ / НШ-ЗКБ без ОБЛІК.xlsx не видно - не порожня;
        штатний, який заступає на вищій посаді без заміни на своїй, - теж не порожня)."""
        return not self._staff_unknown(short) and not self.on(short, day) and not self.combining(short, day)

    def _reason(self, person, short, day_key, resolved):
        """Чому людини person у цей день немає на посаді short: статус ("ВП"),
        NOT_IN_OBLIK, "ТВО <посада>" чи "на посаді <посада>"."""
        pib = pib_key(person.get("pib"))
        if pib in resolved.acting and _key(resolved.acting[pib]) != _key(short):
            return f"ТВО {resolved.acting[pib]}"
        if is_acting(person) and pib in resolved.staff and _key(resolved.staff[pib]) != _key(short):
            return f"на посаді {resolved.staff[pib]}"
        present, why = self._status(person, day_key)
        return "" if present else why

    def _people_text(self, people, short, day_key, resolved, prefix=""):
        return "; ".join(f"{prefix}{person.get('pib') or ''} - {self._reason(person, short, day_key, resolved)}"
                         for person in people)

    # ------------------------------------------------------------ звіти

    def replacements(self, days):
        """[(посада, перший день, останній день, хто відсутній - текст, ТВО), ...]:
        штатного (а КБ і НШ-ЗКБ - і коли штатного немає зовсім) у дні days
        немає в РВЗ, і замість нього діє ТВО."""
        if not self._known:
            return []
        result = []
        for short in self._order:
            staff = self._staff_people(short)
            if not staff and _key(short) not in self._titles:
                continue  # посада лише з ТВО (штатного немає давно) - звично, без підказки
            values = []
            for day in sorted({_as_date(day) for day in days}):
                resolved = self._resolve(day)
                holders = resolved.holders.get(_key(short), [])
                if holders and is_acting(holders[0]):
                    absent = self._people_text(staff, short, day, resolved) if staff else "штатного немає"
                    values.append((day, (absent, id(holders[0]))))
                else:
                    values.append((day, None))
            for first, last, (absent, acting_id) in _spans(values):
                acting = next(person for person in self.people if id(person) == acting_id)
                result.append((short, first, last, absent, acting))
        return result

    def combinations(self, days):
        """[(посада, перший день, останній день, людина, вища посада), ...]: у дні
        days штатний посади - ТВО вищої посади, а замість нього нікого."""
        if not self._known:
            return []
        result = []
        for short in self._order:
            for person in self._staff_people(short):
                pib = pib_key(person.get("pib"))
                values = []
                for day in sorted({_as_date(day) for day in days}):
                    resolved = self._resolve(day)
                    combined = {pib_key(p.get("pib")) for p in resolved.combined.get(_key(short), [])}
                    values.append((day, resolved.acting[pib] if pib in combined else None))
                result.extend((short, first, last, person, higher) for first, last, higher in _spans(values))
        return result

    def vacancies(self, days):
        """[(посада, перший день, останній день, чому нікого - текст), ...]: у дні
        days на посаді нікого, хоча в таблиці для неї хтось є (посада без
        жодного рядка - не підказка: її просто немає в БР)."""
        if not self._known:
            return []
        result = []
        for short in self._order:
            staff, candidates = self._staff_people(short), self.acting_candidates(short)
            if not staff and not candidates:
                continue
            values = []
            for day in sorted({_as_date(day) for day in days}):
                resolved = self._resolve(day)
                if resolved.holders.get(_key(short)) or resolved.combined.get(_key(short)):
                    values.append((day, None))
                    continue
                text = self._people_text(staff, short, day, resolved)
                if candidates:
                    acting_text = self._people_text(candidates, short, day, resolved, prefix="ТВО ")
                    text = f"{text}; {acting_text}" if text else acting_text
                values.append((day, text))
            result.extend((short, first, last, text) for first, last, text in _spans(values))
        return result

    def tvo_rows(self):
        """Дні ТВО командира батальйону й начальника штабу у вигляді колишнього
        аркуша "ТВО" ОБЛІК.xlsx ({"ПОСАДА", "Start", "End", "ЗВАННЯ", "ПІБ",
        "ТВО": True}) - для підписів БР і рапорту командира/ТВО."""
        rows = []
        for short, title in self._titles.items():
            if not self._days:
                holders = self.on(short)
                spans = [(BEGINNING, FOREVER, id(holders[0]))] if holders and is_acting(holders[0]) else []
            else:
                spans = _spans([(day, self._acting_id(short, day)) for day, _column in self._days])
                first, last = self._days[0][0], self._days[-1][0]
                spans = [(BEGINNING if start == first else datetime(start.year, start.month, start.day),
                          FOREVER if end == last else datetime(end.year, end.month, end.day), acting_id)
                         for start, end, acting_id in spans]
            for start, end, acting_id in spans:
                person = next(p for p in self.people if id(p) == acting_id)
                rows.append({"Підрозділ": "", "ПОСАДА": title, "Start": start, "End": end,
                             "ЗВАННЯ": person.get("rank") or "", "ПІБ": person.get("pib") or "", "ТВО": True})
        return rows

    def _acting_id(self, short, day):
        holders = self.on(short, day)
        return id(holders[0]) if holders and is_acting(holders[0]) else None


def date_columns_of(rows):
    """Дні ОБЛІК.xlsx - ключі-дати рядків."""
    return sorted({key for row in rows for key in row if isinstance(key, datetime)})


def officials_for(oblik_rows=None, date_columns=None, people=None):
    """Officials за книгою налаштувань (constants) і рядками ОБЛІК.xlsx."""
    from constants import (
        ACQUAINTANCE_PEOPLE, COMMANDER_TITLE, HIGHER_COMMANDER_TITLE, SEQUENCE, SEQUENCE_HIGHER_COMMANDER,
        TVO_PRESENT_STATUSES,
    )

    if date_columns is None:
        date_columns = date_columns_of(oblik_rows or [])
    return Officials(ACQUAINTANCE_PEOPLE if people is None else people, oblik_rows, date_columns,
                     TVO_PRESENT_STATUSES, (HIGHER_COMMANDER_TITLE, COMMANDER_TITLE),
                     (*SEQUENCE_HIGHER_COMMANDER, *SEQUENCE))


def tvo_rows(people, oblik_rows, commander_title, chief_title, present_statuses=None, date_columns=None):
    """Officials(...).tvo_rows() - дні ТВО командира батальйону (commander_title)
    і начальника штабу (chief_title) за рядками ОБЛІК.xlsx oblik_rows."""
    if present_statuses is None:
        from constants import TVO_PRESENT_STATUSES as present_statuses
    if date_columns is None:
        date_columns = date_columns_of(oblik_rows)
    return Officials(people, oblik_rows, date_columns, present_statuses, (commander_title, chief_title)).tvo_rows()


# ---------------------------------------------------------------- цей запуск

# Хто на посадах у дні цього запуску (process_generate_br - officials_in_use):
# шапки, завдання й аркуші доведення всіх БР беруть це звідси.
_IN_USE = {"officials": None}


@contextmanager
def officials_in_use(officials):
    """На час генерації БР посади визначаються за officials (з ОБЛІК.xlsx)."""
    previous = _IN_USE["officials"]
    _IN_USE["officials"] = officials
    try:
        yield officials
    finally:
        _IN_USE["officials"] = previous


def current_officials():
    """Officials цього запуску (officials_in_use), а поза ним - таблиця "Хто
    ознайомлюється" без ОБЛІК.xlsx."""
    return _IN_USE["officials"] if _IN_USE["officials"] is not None else officials_for()


def staffed(shorts, day):
    """Скорочені посади shorts (напр. "Адресати БР (заступники)"), на яких у
    день day хтось є, - у тому самому порядку."""
    officials = current_officials()
    try:
        day = None if day is None else _as_date(day)
    except ValueError:
        day = None
    return [short for short in shorts if not officials.is_vacant(short, day)]


def is_vacant_title(title, shorts, day):
    """Чи заголовок завдання title (напр. "ЗКБзА" чи "ЗКБзА (щось)") - посада з
    shorts, на якій у день day нікого."""
    head = str(title or "").split("(")[0]
    match = next((short for short in shorts if _key(short) == _key(head)), None)
    return match is not None and match not in staffed([match], day)
