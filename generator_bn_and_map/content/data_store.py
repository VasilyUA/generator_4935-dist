"""Дані проєкту - два джерела:
  resources/НАЛАШТУВАННЯ.xlsx - те, що штаб вводить руками: unit, bn (NUMBER,
                             TIME, KSP_NAME), map (STAFF_COMMENT, RELIABILITY,
                             PLATFORM_TYPE) - див. utils/settings_book.py;
  resources/data_auto.json - те, що веде програма: текст-шаблон БН
                             (bn_document), штабні рішення (staff), коди SIDC
                             (map), координати КСП/ЗКП попереднього наказу
                             (previous) і кеш ПБД (pbd).
load_data склеює їх в один словник (data["bn"]["document"], data["staff"],
data["pbd"] …), тож генератори не знають про розподіл; save_auto_data пише
лише автоматичну частину, книгу налаштувань програма не змінює.

Колишній resources/data.json (ручна частина до книги) лишився тільки як
джерело для одноразового переносу - migrate_layout і settings_book.

Тут же кеш "pbd" - позиції, рубежі та блоки тексту з останніх ПБД і РОП_ВОП.
Вручну виправлені в ньому значення (on_map, sidc) переживають оновлення."""
import copy
import json
import math
import os
import re
import tempfile
from datetime import datetime

from utils.json_format import dumps_compact
from utils.mgrs import mgrs_to_latlon

# Ручні поля (книга налаштувань); решта полів bn/map - автоматичні (data_auto.json).
MANUAL_BN_KEYS = ("NUMBER", "TIME", "KSP_NAME")
MANUAL_MAP_KEYS = ("STAFF_COMMENT", "RELIABILITY", "PLATFORM_TYPE")
# Значення попереднього наказу (data_auto.json → previous) - третє джерело
# після БР і ПБД: {ключ у контексті БН: ключ у previous}.
PREVIOUS_FIELDS = {"ksp_mgrs": "KSP_MGRS", "zkp_mgrs": "ZKP_MGRS", "ksp_place": "KSP_PLACE", "map_edition": "MAP_EDITION"}
_PREVIOUS_KEYS = tuple(PREVIOUS_FIELDS.values())

# Типи позицій, які з РОП_ВОП потрапляють на карту як точки (БРО/РОП/ВОП -
# райони, не точки).
_POINT_TYPES = {"КСП", "ВП", "ПВ", "СП", "ВЗ", "ТЗ", "ХАБ", "ПУ", "СПАР", "ЗКП"}
# Лінії, які за замовчуванням наносяться на карту (решта зберігається в кеші
# з on_map: false - можна ввімкнути вручну).
DEFAULT_LINES_ON_MAP = {"bro", "flot", "boundary_right", "boundary_left", "rop"}
_SAME_POSITION_METERS = 15
_PRESERVED_POINT_FIELDS = ("on_map", "sidc")


def _read_json(path):
    if not path or not os.path.isfile(path):
        return {}
    with open(path, encoding="utf-8") as f:
        return json.load(f)


def merge_data(manual, auto):
    """Ручні налаштування + data_auto.json -> один словник. Ручні значення важливіші за
    автоматичні (якщо ключ є в обох), кеш ПБД - завжди з data_auto.json."""
    data = copy.deepcopy(manual or {})
    auto = auto or {}
    bn_auto = dict(auto.get("previous") or {})
    if "bn_document" in auto:
        bn_auto["document"] = auto["bn_document"]
    for section, values in (("bn", bn_auto), ("map", auto.get("map") or {})):
        for key, value in values.items():
            data.setdefault(section, {}).setdefault(key, value)
    if "staff" in auto:
        data.setdefault("staff", auto["staff"])
    if "pbd" in auto:
        data["pbd"] = auto["pbd"]
    return data


def split_data(data):
    """Склеєний словник -> (ручна частина - вміст книги налаштувань, автоматична
    для data_auto.json)."""
    manual, auto = {}, {}
    for key, value in (data or {}).items():
        if key == "bn":
            manual["bn"] = {k: v for k, v in value.items() if k in MANUAL_BN_KEYS}
            previous = {k: v for k, v in value.items() if k in _PREVIOUS_KEYS}
            if previous:
                auto["previous"] = previous
            if "document" in value:
                auto["bn_document"] = value["document"]
        elif key == "map":
            manual["map"] = {k: v for k, v in value.items() if k in MANUAL_MAP_KEYS}
            auto_map = {k: v for k, v in value.items() if k not in MANUAL_MAP_KEYS}
            if auto_map:
                auto["map"] = auto_map
        elif key in ("staff", "pbd"):
            auto[key] = value
        elif key == "lines":
            continue      # рубежі - окремий ручний файл (рубежі.json), програма його не пише
        else:
            manual[key] = value
    ordered = {key: auto[key] for key in ("previous", "map", "staff", "bn_document", "pbd") if key in auto}
    return manual, ordered


def read_lines(path):
    """рубежі.json -> список рубежів ([] - якщо файлу немає). Файл штаб пише
    руками, тож помилка в ньому - зрозуміле повідомлення, а не трасування."""
    if not path or not os.path.isfile(path):
        return []
    try:
        with open(path, encoding="utf-8") as f:
            content = json.load(f)
    except json.JSONDecodeError as e:
        raise ValueError(f"{os.path.basename(path)}: помилка в рядку {e.lineno}, позиція {e.colno} - {e.msg}") from e
    lines = content.get("lines") if isinstance(content, dict) else content
    if not isinstance(lines, list):
        raise ValueError(f'{os.path.basename(path)}: очікується {{"lines": [ … ]}} - список рубежів.')
    return lines


def load_data(manual, auto_path=None, lines_path=None):
    """Ручні налаштування (словник з книги) + data_auto.json і рубежі.json, якщо
    вказано -> склеєний словник (рубежі - data["lines"])."""
    data = merge_data(manual, _read_json(auto_path))
    if lines_path:
        data["lines"] = read_lines(lines_path)
    return data


def save_data(path, data):
    """Новий вміст пишеться в тимчасовий файл поруч і лише тоді атомарно
    замінює файл - збій під час запису не лишить напівзаписаний файл, тож
    окрема резервна копія (.bak з тими самими даними) не потрібна. Короткі
    списки й об'єкти - в один рядок (utils/json_format.py)."""
    directory = os.path.dirname(os.path.abspath(path))
    os.makedirs(directory, exist_ok=True)
    fd, tmp_path = tempfile.mkstemp(prefix=".data-", suffix=".json", dir=directory)
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as f:
            f.write(dumps_compact(data))
            f.write("\n")
        os.replace(tmp_path, path)
    except BaseException:
        if os.path.exists(tmp_path):
            os.remove(tmp_path)
        raise


def save_auto_data(path, data):
    """Записує в data_auto.json автоматичну частину склеєного словника."""
    save_data(path, split_data(data)[1])


def migrate_layout(path, auto_path):
    """Найстаріший data.json (усе в одному файлі) -> data.json лише з ручними
    полями (з нього далі створюється книга налаштувань) + data_auto.json з
    рештою. Спершу пишеться data_auto.json, потім data.json,
    тож перерваний запис нічого не губить. -> True, якщо файл розділено."""
    manual = _read_json(path)
    if not split_data(manual)[1]:
        return False
    new_manual, new_auto = split_data(merge_data(manual, _read_json(auto_path)))
    save_data(auto_path, new_auto)
    save_data(path, new_manual)
    return True


def normalize_name(name):
    return re.sub(r"[^0-9A-ZА-ЯІЇЄҐ]", "", (name or "").upper().replace("Ё", "Е"))


def _names_match(a, b):
    a, b = normalize_name(a), normalize_name(b)
    if not a or not b:
        return False
    if a == b:
        return True
    # "АЛЬФА" / "АЛЬФИ" - однина/множина того самого позивного.
    shorter, longer = sorted((a, b), key=len)
    return len(shorter) >= 4 and longer.startswith(shorter) and len(longer) - len(shorter) <= 2


def distance_m(mgrs_a, mgrs_b):
    a, b = mgrs_to_latlon(mgrs_a), mgrs_to_latlon(mgrs_b)
    if a is None or b is None:
        return math.inf
    lat1, lon1, lat2, lon2 = map(math.radians, (*a, *b))
    h = math.sin((lat2 - lat1) / 2) ** 2 + math.cos(lat1) * math.cos(lat2) * math.sin((lon2 - lon1) / 2) ** 2
    return 2 * 6371000 * math.asin(math.sqrt(h))


def _find_entry(point, entries, used):
    candidates = [(i, e) for i, e in enumerate(entries) if i not in used and e.type in _POINT_TYPES]
    for i, entry in candidates:
        if point.name and normalize_name(entry.name) == normalize_name(point.name):
            return i, entry
    for i, entry in candidates:
        if point.name and _names_match(entry.name, point.name):
            return i, entry
    for i, entry in candidates:
        if entry.mgrs and distance_m(entry.mgrs[0], point.mgrs) <= _SAME_POSITION_METERS:
            return i, entry
    return None, None


def _report_datetime(date_text, time_text):
    try:
        moment = datetime.strptime(f"{date_text} {time_text or '00.00'}", "%d.%m.%Y %H.%M")
    except ValueError:
        return ""
    return moment.strftime("%Y-%m-%dT%H:%M:%S")


def _label(type_, name):
    return f"{type_} «{name}»" if name else type_


def build_pbd_cache(report, table, previous=None, folder_name=""):
    """ПБД (+ необов'язково РОП_ВОП) -> словник для data_auto.json["pbd"] і список
    попереджень. Тип і кількість о/с беруться з РОП_ВОП (там точніше: напр.
    "Вогнева засідка" замість загального "ВП"), координати - з ПБД."""
    warnings = list(report.warnings)
    entries = list(table.entries) if table else []
    if table:
        warnings.extend(table.warnings)
    previous = previous or {}
    previous_points = {(p.get("type"), p.get("name")): p for p in previous.get("points", [])}
    previous_lines = {(l.get("kind"), l.get("ref", "")): l for l in previous.get("lines", [])}

    used = set()
    points = []
    for point in report.points:
        index, entry = _find_entry(point, entries, used)
        type_, quantity = point.type, None
        if entry is not None:
            used.add(index)
            quantity = entry.quantity
            if entry.type != "ЗКП":
                type_ = entry.type
            if entry.name and normalize_name(entry.name) != normalize_name(point.name):
                warnings.append(
                    f"Назви розходяться: ПБД {_label(point.type, point.name)} / РОП_ВОП {_label(entry.type, entry.name)} - взято назву з ПБД."
                )
        elif table and point.name:
            warnings.append(f"{_label(point.type, point.name)} є в ПБД, але немає в РОП_ВОП - кількість о/с невідома.")
        points.append({
            "type": type_, "name": point.name, "mgrs": point.mgrs, "quantity": quantity,
            "group": point.group, "rop": point.rop, "on_map": True,
        })

    for i, entry in enumerate(entries):
        if i in used or entry.type not in _POINT_TYPES or not entry.mgrs:
            continue
        if entry.type != "ЗКП":
            warnings.append(f"{_label(entry.type, entry.name)} є лише в РОП_ВОП - додано з його координатами.")
        points.append({
            "type": entry.type, "name": entry.name, "mgrs": entry.mgrs[0], "quantity": entry.quantity,
            "group": "РОП_ВОП", "rop": "", "on_map": True,
        })

    for point in points:
        old = previous_points.get((point["type"], point["name"]))
        if old:
            for field_name in _PRESERVED_POINT_FIELDS:
                if field_name in old:
                    point[field_name] = old[field_name]

    lines = []
    for line in report.lines:
        old = previous_lines.get((line.kind, line.ref))
        entry = {"kind": line.kind, "ref": line.ref, "mgrs": list(line.mgrs), "on_map": line.kind in DEFAULT_LINES_ON_MAP}
        if old:
            for field_name in ("on_map", "name", "sidc"):
                if field_name in old:
                    entry[field_name] = old[field_name]
        lines.append(entry)

    cache = {
        "updated": datetime.now().strftime("%Y-%m-%dT%H:%M:%S"),
        "folder": folder_name,
        "source": os.path.basename(report.path),
        "rop_vop_source": os.path.basename(table.path) if table else "",
        "report_datetime": _report_datetime(report.report_date, report.report_time),
        "ksp_place": report.ksp_place,
        "map_edition": report.map_edition,
        "ksp_mgrs": report.ksp_mgrs,
        "zkp_mgrs": table.zkp_mgrs if table else "",
        "reserve_areas": report.reserve_areas,
        "blocks": report.blocks,
        "points": points,
        "lines": lines,
    }
    return cache, warnings
