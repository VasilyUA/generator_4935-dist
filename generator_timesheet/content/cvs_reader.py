"""Книга ЦВС з resources/addons - ще одне джерело очікуваних періодів для
звірки Табеля (content/addon_mismatch_checker.py). Записи такого самого
вигляду, як у content/addon_reader.py (book61). Що звіряти, описує аркуш
"map" самої книги (колонка B - потрібні колонки, C - умова):

- ВЛК - від "Дата проходження ВЛК" до дати в тексті "Номер ВЛК/Номер
  протоколу/Свідоцтво про хворобу" ("... від 16.01.2026" - завершення). Якщо
  дата лише одна, ВЛК - один день (на реальних даних "Дата проходження ВЛК"
  майже ніколи не заповнюють). Дата проходження є, а клітинки документа й
  "Рішення влк" порожні - ВЛК ще триває (період відкритий).
- ЗВФН - від "Дата початку" до "Дата завершення".
- ШП/ЛМР/БПШП - аркуш лікування: від "Дата Надходження в мед заклад" до
  "Дата виписки" (порожня - період відкритий). Бойове і "після полону" -
  "БПШП" (і в закладі власної частини); решта в закладі власної військової
  частини (OWN_MILITARY_UNIT_CODES) - "ЛМР", небойове деінде - будь-який з
  ШП/ЛМР/ВПСЗ (_medical_status).
- БЗ - з "Дата зникнення", відкритий; рядки зі статусом СЗЧ не враховуються
  (map: "не враховуючи сзч"). map називає ще "Дата зарахування в частини",
  але це дата зарахування на службу, за роки до зникнення: з неї "БЗ"
  перекрив би всі пізніші події.
- полон - від "Дата в полоні" до "Дата звільнення з полону" включно (рішення
  користувача 23.12.2026: день звільнення - ще полон).
- Загиб - лише з дати в колонці "лікарське свідоцтво про смерть (номер,
  дата)", тобто після медичного документа (рішення користувача). Без дати
  свідоцтва запису немає, і статус лишається БЗ з інших джерел; "Дата втрат
  (смерті) особового складу" не враховується. Період відкритий.

Аркуш шукається за заголовками колонок, а не за назвою: у назвах аркушів і
файлу бувають позначення підрозділів, а заголовки - не завжди в першому
рядку. Назва аркуша без зайвих пробілів іде в колонку "Джерело" звіту."""

import re
from datetime import date, datetime

from constants import ADDON_NON_COMBAT_TREATMENT_STATUS
from content.addon_reader import _HOSPITALIZED_RE, _as_date, _is_own_unit, vlk_conclusion

_HEADER_SEARCH_ROWS = 5
_DATE_TEXT_RE = re.compile(r"\d{2}\.\d{2}\.\d{4}")
_DATED_FROM_RE = re.compile(r"від\s+(\d{2}\.\d{2}\.\d{4})", re.IGNORECASE)

_VLK_HEADERS = ("ПІБ", "Дата проходження ВЛК")
_VLK_DOCUMENT = "Номер ВЛК/Номер протоколу/Свідоцтво про хворобу"
_VLK_DECISION = "Рішення влк"
# Чи по пораненню ("тяжке по пораненню", "не по пораненню (соматичний)").
_VLK_WOUND_NOTES = ("Травма легка/середня/тяжка", "Примітки")
# Дата в номері довідки: "№2026-1028-1527-..." - 28.10.2026. На реальних
# даних вона та сама, що й "від 28.10.2026", чи на кілька днів раніша.
_DATE_IN_NUMBER_RE = re.compile(r"(20\d{2})-(\d{2})(\d{2})-\d{3}")
_ZVFN_HEADERS = ("ПІБ", "Дата початку", "Дата завершення")
_MEDICAL_HEADERS = (
    "Прізвище ім'я по батькові", "Дата Надходження в мед заклад", "Дата виписки",
    "соматика / травмування / поранення", "Лікувальний заклад",
)
_MISSING_HEADERS = ("ПІБ", "Дата зникнення")
_MISSING_STATUS = "Статус"
_CAPTIVITY_HEADERS = ("ПІБ", "Дата в полоні")
_CAPTIVITY_END = "Дата звільнення з полону"
_KILLED_HEADERS = ("ПІБ", "Дата втрат (смерті) особового складу")
_KILLED_CERTIFICATE = "лікарське свідоцтво про смерть (номер, дата)"

_ALL_HEADER_SETS = (_VLK_HEADERS, _ZVFN_HEADERS, _MEDICAL_HEADERS, _MISSING_HEADERS, _CAPTIVITY_HEADERS, _KILLED_HEADERS)


def _norm(value):
    if value is None:
        return ""
    return " ".join(str(value).replace("’", "'").replace("ʼ", "'").split()).lower()


def _date(value, pattern=_DATE_TEXT_RE):
    """Дата з клітинки або з тексту (pattern - яку саме дату шукати в тексті)."""
    direct = _as_date(value)
    if direct is not None or not isinstance(value, str):
        return direct
    match = pattern.search(value)
    if match is None:
        return None
    try:
        return datetime.strptime(match.group(match.lastindex or 0), "%d.%m.%Y").date()
    except ValueError:
        return None


def _find_header(ws, headers):
    """(рядок заголовків, {нормалізований заголовок: колонка}), якщо в одному
    з перших _HEADER_SEARCH_ROWS рядків ws є всі headers (без урахування
    регістру й зайвих пробілів), інакше None."""
    wanted = [_norm(header) for header in headers]
    for row in ws.iter_rows(max_row=_HEADER_SEARCH_ROWS):
        columns = {}
        for cell in row:
            if cell.value is not None:
                columns.setdefault(_norm(cell.value), cell.column)
        if all(header in columns for header in wanted):
            return row[0].row, columns
    return None


def _find_table(wb, headers):
    """(аркуш, рядок заголовків, колонки) першого аркуша книги, де є всі
    headers (_find_header), або None."""
    for ws in wb.worksheets:
        found = _find_header(ws, headers)
        if found is not None:
            return (ws, *found)
    return None


def _rows(table, headers):
    """(ПІБ, {заголовок: значення}) для кожного рядка даних. Рядки, де замість
    ПІБ немає тексту (номери колонок, підзаголовки), пропускаються; заголовок,
    якого на аркуші немає, дає None."""
    ws, header_row, columns = table
    found = {header: columns.get(_norm(header)) for header in headers}
    pib_col = found[headers[0]]
    max_col = max(col for col in found.values() if col is not None)
    for values in ws.iter_rows(min_row=header_row + 1, max_col=max_col, values_only=True):
        pib_raw = values[pib_col - 1]
        if not isinstance(pib_raw, str) or not any(ch.isalpha() for ch in pib_raw):
            continue
        yield pib_raw, {header: values[col - 1] if col else None for header, col in found.items()}


def _record(ws, pib_raw, status, start, end, arrival_date=None):
    return {
        "pib_raw": pib_raw, "status": status, "start_date": start, "end_date": end,
        "source_sheet": ws.title.strip(), "arrival_date": arrival_date,
    }


def _read(wb, headers, optional, build):
    """Записи аркуша, знайденого за headers. build(ws, pib_raw, row) повертає
    запис або None - тоді рядок пропускається."""
    table = _find_table(wb, headers)
    if table is None:
        return []
    records = []
    for pib_raw, row in _rows(table, headers + optional):
        record = build(table[0], pib_raw, row)
        if record is not None:
            records.append(record)
    return records


def _vlk_record(ws, pib_raw, row):
    """Початок - "Дата проходження ВЛК", кінець - дата документа ("від
    20.10.2026"); на реальних даних документ з'являється через 0-6 днів після
    початку. Якщо дата лише одна (чи документ старший за початок) - один
    день.

    Виняток - "Дата проходження ВЛК" є, а клітинки документа й "Рішення влк"
    порожні: ВЛК ще триває, період відкритий (рішення користувача 23.12.2026;
    реальні випадки: ВЛК з 10.11, людина з неї ще не прибула, а звірка з 30.11
    щодня писала "немає запису на аркуші ВЛК"; так само ВЛК 13.10, документ -
    аж 18.12 окремим рядком). Рішення ВЛК ("придатний") без документа - ВЛК
    уже закінчилась; текст документа без дати ("Стаціонар", "Відсутня
    інформація...") - людину під час ВЛК поклали до шпиталю. В обох випадках
    ВЛК - один день."""
    document = row[_VLK_DOCUMENT]
    passed = _date(row["Дата проходження ВЛК"])
    concluded = _date(document, _DATED_FROM_RE) or _date(document)
    start = passed or concluded
    if start is None:
        return None
    if concluded is None and not _norm(document) and not _norm(row[_VLK_DECISION]):
        return _record(ws, pib_raw, "ВЛК", start, None)
    end = concluded if concluded is not None and concluded >= start else start
    record = _record(ws, pib_raw, "ВЛК", start, end, arrival_date=end)
    # Без дати документа "один день" - лише припущення, а не відомий кінець
    # ВЛК, тож відкритий запис іншої книги ним не обривається. Реальний
    # випадок: book61 - ВЛК з 13.10 без кінця, ЦВС - лише дата проходження
    # 13.10 (тоді ще й порожня клітинка документа давала один день), а ВЛК
    # триває.
    record["end_assumed"] = end != concluded
    return record


def _zvfn_record(ws, pib_raw, row):
    start = _date(row["Дата початку"])
    return _record(ws, pib_raw, "ЗВФН", start, _date(row["Дата завершення"])) if start else None


def _medical_status(facility, kind):
    """Статус за аркушем лікування (рішення користувача): "після полону" і все
    бойове ("поранення бойове", "травмування бойове", "реабілітація бойове
    поранення", "поранення" без уточнення) - "БПШП", хоч би де лікувався,
    навіть у закладі власної частини (реальний випадок: "поранення бойове",
    заклад "В/ч А4935" - колись давало "ЛМР", і Табель з ЛМР замість БПШП
    проходив звірку без розбіжності). Решта в закладі власної частини - "ЛМР"
    (як і в book61); небойове деінде ("... не бойове", соматика,
    травмування) - будь-який з ADDON_NON_COMBAT_TREATMENT_STATUS
    (ШП/ЛМР/ВПСЗ). "не бойов" перевіряється раніше за "бойов": "травмування
    не бойове" й "поранення не бойове" колись хибно давали "БПШП". Незнайомий
    вид поза власною частиною - None (рядок не звіряється)."""
    kind = _norm(kind)
    non_combat = "не бойов" in kind
    if "полон" in kind or (not non_combat and ("бойов" in kind or "поранен" in kind)):
        return "БПШП"
    if _is_own_unit(facility):
        return "ЛМР"
    if non_combat or "травм" in kind or "соматик" in kind:
        return ADDON_NON_COMBAT_TREATMENT_STATUS
    return None


def _medical_record(ws, pib_raw, row):
    status = _medical_status(row["Лікувальний заклад"], row["соматика / травмування / поранення"])
    start = _date(row["Дата Надходження в мед заклад"])
    if status is None or start is None:
        return None
    end = _date(row["Дата виписки"])
    return _record(ws, pib_raw, status, start, end, arrival_date=end)


def _missing_record(ws, pib_raw, row):
    start = _date(row["Дата зникнення"])
    if start is None or "сзч" in _norm(row[_MISSING_STATUS]):
        return None
    return _record(ws, pib_raw, "БЗ", start, None)


def _captivity_record(ws, pib_raw, row):
    """Полон по "Дата звільнення з полону" включно (рішення користувача
    23.12.2026; реальний випадок: звільнення 15.12, шпиталь з 16.12, у Табелі
    полон по 15.12 - а звірка писала "немає запису на аркуші В полоні" за
    15.12). Дати звільнення немає - період відкритий."""
    start = _date(row["Дата в полоні"])
    if start is None:
        return None
    return _record(ws, pib_raw, "полон", start, _date(row[_CAPTIVITY_END]))


def _killed_record(ws, pib_raw, row):
    """"Загиб" - лише з дати лікарського свідоцтва про смерть ("№... від
    08.10.2026"). Якщо свідоцтва чи дати в ньому немає, запису немає: статус
    лишається БЗ з інших джерел (напр. book61 "Алф2"). "Дата втрат (смерті)
    особового складу" не враховується - реальний випадок: свідоцтва не було,
    а з дати втрат 2024 року чекали "Загиб" замість БЗ у Табелі."""
    certificate = row[_KILLED_CERTIFICATE]
    start = _date(certificate, _DATED_FROM_RE) or _date(certificate)
    return _record(ws, pib_raw, "Загиб", start, None) if start else None


def _date_in_number(document):
    match = _DATE_IN_NUMBER_RE.search(document) if isinstance(document, str) else None
    try:
        return date(*map(int, match.groups())) if match else None
    except ValueError:
        return None


def _conclusion_date(row):
    """День висновку ВЛК - дата документа ("Довідка військово-лікарської
    комісії ... від 17.11.2026"). Її не прочитати, а рішення є (реальний
    випадок: "... від 28.10.206") - дата з номера довідки чи "Дата проходження
    ВЛК". None - висновку немає: рішення не записано чи людину під час ВЛК
    поклали до шпиталю ("Стаціонар", "Госпіталізований під час ...")."""
    document, decision = row[_VLK_DOCUMENT], row[_VLK_DECISION]
    dated = _date(document, _DATED_FROM_RE) or _date(document)
    if dated is not None or not _norm(decision):
        return dated
    if _HOSPITALIZED_RE.search(_norm(decision)):
        return None
    return _date_in_number(document) or _date(row["Дата проходження ВЛК"])


def read_vlk_conclusions(wb):
    """Висновки ВЛК аркуша ВЛК (content/addon_reader.py::vlk_conclusion): від
    "Дата проходження ВЛК" до дати документа (_conclusion_date), рішення -
    "Рішення влк", поранення - ще й за _VLK_WOUND_NOTES."""
    table = _find_table(wb, _VLK_HEADERS)
    if table is None:
        return []
    conclusions = []
    for pib_raw, row in _rows(table, _VLK_HEADERS + (_VLK_DOCUMENT, _VLK_DECISION) + _VLK_WOUND_NOTES):
        concluded = _conclusion_date(row)
        if concluded is not None:
            conclusions.append(vlk_conclusion(
                pib_raw, _date(row["Дата проходження ВЛК"]), concluded, table[0].title.strip(), row[_VLK_DECISION],
                *(row[note] for note in _VLK_WOUND_NOTES)))
    return conclusions


def is_cvs_workbook(wb):
    """Книга ЦВС - якщо хоча б один аркуш має заголовки з переліку вище."""
    return any(_find_table(wb, headers) is not None for headers in _ALL_HEADER_SETS)


def read_all_period_records(wb, source_file):
    """Усі записи книги ЦВС. source_file - ім'я файлу без розширення (префікс
    колонки "Джерело", як і в content/addon_reader.py)."""
    records = (
        _read(wb, _VLK_HEADERS, (_VLK_DOCUMENT, _VLK_DECISION), _vlk_record)
        + _read(wb, _ZVFN_HEADERS, (), _zvfn_record)
        + _read(wb, _MEDICAL_HEADERS, (), _medical_record)
        + _read(wb, _MISSING_HEADERS, (_MISSING_STATUS,), _missing_record)
        + _read(wb, _CAPTIVITY_HEADERS, (_CAPTIVITY_END,), _captivity_record)
        + _read(wb, _KILLED_HEADERS, (_KILLED_CERTIFICATE,), _killed_record)
    )
    for record in records:
        record["source_file"] = source_file
    return records
