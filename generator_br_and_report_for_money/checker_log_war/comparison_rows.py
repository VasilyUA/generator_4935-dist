"""Що написати у звіті про різницю витягів і ЖБД (comparison_report.py): рядки таблиць
"де - зараз у ЖБД - має бути, як у витязі". Однакова зміна в кількох абзацах чи
пунктах - один рядок: замінити її можна всюди однаково."""
import re
from collections import OrderedDict
from dataclasses import dataclass, field
from itertools import groupby

from checker_log_war.extract_comparison import ABSENT, EXTRA, MISSING, MOVED, has_order_line
from checker_log_war.text_changes import ADD, LETTERS, ORDER, RANK, REMOVE, SIGNS, SMALL, TEXT, context_sides

# Скільки сусідніх слів показати біля зміни, щоб знайти її в тексті.
_CONTEXT = 4
# Більше змін в одному абзаці - усі в одному рядку таблиці, з меншою кількістю сусідніх слів.
_MANY_CHANGES, _CONTEXT_OF_MANY = 5, 3
# Від якої частки змінених абзаців радити замінити весь текст пункту.
_MOSTLY_CHANGED = 2 / 3
# Дрібні зміни в більшій кількості абзаців - без переліку цих абзаців.
_MANY_NAMES = 6


def plural(number, one, few, many):
    tail = number % 100
    if 11 <= tail <= 14:
        return many
    tail %= 10
    return one if tail == 1 else few if 2 <= tail <= 4 else many


def count_text(number, one, few, many):
    return f"{number} {plural(number, one, few, many)}"


def _name_words(text, extra):
    """Перші слова абзацу, з яких видно, про кого він: "2 рмп", "мін. батр.", "НШ-ЗКБ"."""
    parts = text.split()
    size = next((index for index, part in enumerate(parts, 1) if re.search(r"[^\W\d]", part)), 1)
    word = re.sub(r"[^\w'’\-]", "", parts[size - 1])
    while size < len(parts) and parts[size - 1].endswith(".") and parts[size].endswith("."):
        size += 1   # "мін. батр."
    abbreviation = len(word) <= 5 or sum(char.isupper() for char in word) > 1
    ends = parts[size - 1][-1] in ".:,;" or (size < len(parts) and parts[size].startswith("("))
    if not abbreviation and not ends:   # звичайне слово: з одного "Управління" ще не ясно
        extra += 2
    name = " ".join(parts[:size + extra]).rstrip(",:;(")
    if name.count(".") == 1:
        name = name.rstrip(".")
    return name + ("..." if extra and size + extra < len(parts) else "")


def paragraph_names(texts):
    """{текст абзацу: коротка назва}; однакові назви доповнюються наступними словами."""
    names = {text: _name_words(text, 0) for text in texts}
    repeated = [text for text, name in names.items() if list(names.values()).count(name) > 1]
    names.update((text, _name_words(text, 2)) for text in repeated)
    if has_order_line(texts):
        names[texts[0]] = "перший рядок"
    return names


@dataclass(eq=False)
class Row:
    """Рядок таблиці дня: де (пункти й абзаци), що в ЖБД зараз, як має бути.
    left і right - абзаци клітинок: [[(шматок, вигляд)]]; вигляд: "", "old", "new", "note"."""
    left: list
    right: list
    note: str = ""
    places: OrderedDict = field(default_factory=OrderedDict)   # {пункт: [назви абзаців]}
    counts: list = field(default_factory=list)                 # у скількох місцях кожного абзацу

    def add_place(self, point, name, count=1):
        names = self.places.setdefault(point, [])
        if name and name not in names:
            names.append(name)
        self.counts.append(count)

    def place_lines(self):
        """Перша клітинка: [("Пункти 5 і 6", "2 рмп, рвп")]."""
        groups = OrderedDict()
        for point, names in sorted(self.places.items()):
            groups.setdefault(tuple(names), []).append(point)
        return [(("Пункт " if len(points) == 1 else "Пункти ") + " і ".join(map(str, points)), ", ".join(names))
                for names, points in groups.items()]

    def notes(self):
        """Примітки першої клітинки: "2 рази в абзаці"."""
        total = sum(self.counts)
        if total == len(self.counts):
            times = ""
        elif len(self.counts) == 1:
            times = f"{count_text(total, 'раз', 'рази', 'разів')} в абзаці"
        else:
            times = f"усього {count_text(total, 'місце', 'місця', 'місць')}"
        return [note for note in (self.note, times) if note]

    def content(self):
        """Усе, що буде написано в рядку."""
        return self.place_lines(), self.notes(), self.left, self.right


def _note(text):
    return text, "note"


def _marked(parts, look):
    return [(text, look if changed else "") for text, changed in parts]


def _text_row(changes, size, note=""):
    """Зміни слів одного абзацу. Якщо слово лише зайве чи його лише бракує, другого
    кольору немає - тоді словами, що зробити."""
    places = [place for change in changes for place in [(change.old, change.new), *change.more]]
    old, new = (_marked(side, look) for side, look in zip(context_sides(places, size), ("old", "new")))
    if not any(look for _text, look in new):
        new.append(_note("  (червоне прибрати)"))
    if not any(look for _text, look in old):
        old.append(_note("  (дописати зелене)"))
    return Row([old], [new], note)


def _people_lines(people, look):
    """Кожна людина з нового рядка, а в дужках - після кого вона в списку."""
    lines, previous = [], None
    for person, after in people:
        lines.append([(person, look)] + ([_note(f"  (після: {after})")] if after and after != previous else []))
        previous = person
    return lines


def _change_row(change):
    if change.kind == TEXT:
        return _text_row([change], _CONTEXT)
    if change.kind == RANK:
        return Row(*([[(rank, look), (f" {name}", "")] for rank, name in people]
                     for people, look in ((change.old, "old"), (change.new, "new"))), "інше звання")
    one = len(change.old or change.new) == 1
    if change.kind == REMOVE:
        return Row([[(person, "old")] for person, _after in change.old],
                   [[_note(f"прибрати: у витязі {'цієї людини' if one else 'цих людей'} немає")]])
    if change.kind == ADD:
        return Row([[_note(f"у списку {'цієї людини' if one else 'цих людей'} немає")]], _people_lines(change.new, "new"))
    return Row(_people_lines(change.old, "old"), _people_lines(change.new, "new"), "інше місце в списку")


def _small_rows(changes):
    """Великі літери - один рядок, розділові знаки - другий, на весь витяг.
    changes - [(пункт, назва абзацу, зміна)]."""
    rows = []
    for kind, note in ((LETTERS, "лише великі літери"), (SIGNS, "лише розділові знаки")):
        row, found = Row([], [], note), OrderedDict()
        for point, name, change in changes:
            if change.kind == kind:
                row.add_place(point, name)
                found.setdefault(change.key, [change, 0])[1] += change.count
        if not found:
            continue
        for point, names in row.places.items():
            if len(names) > _MANY_NAMES:
                row.places[point] = [count_text(len(names), "абзац", "абзаци", "абзаців")]
        if kind == LETTERS:
            row.left.append(_listed([change.old for change, _places in found.values()], "old"))
            row.right.append(_listed([change.new for change, _places in found.values()], "new"))
        else:   # приклад і скільки таких місць
            for change, count in sorted(found.values(), key=lambda item: -item[1]):
                row.left.append([(change.old, "old")] + ([_note(f"  ({count_text(count, 'місце', 'місця', 'місць')})")] if count > 1 else []))
                row.right.append([(change.new, "new")])
        rows.append(row)
    return rows


def _listed(texts, look):
    parts = []
    for text in OrderedDict.fromkeys(texts):
        parts += ([(", ", "")] if parts else []) + [(text, look)]
    return parts


def _short(text, limit=160):
    return text if len(text) <= limit else text[:limit].rsplit(" ", 1)[0] + " ..."


def _missing_row(findings, names, extract):
    """Абзаци витягу поспіль, яких у ЖБД немає."""
    after = findings[0].after
    what = "цього абзацу" if len(findings) == 1 else f"цих {count_text(len(findings), 'абзацу', 'абзаців', 'абзаців')}"
    where = f" після абзацу «{names.get(after) or _short(after, 40)}»" if after else ""
    lines = [[(_short(finding.extract_text, 160 if len(findings) < 4 else 60), "new")] for finding in findings]
    return Row([[_note(f"{what} немає")]], lines + [[_note(f"(скопіювати з витягу {extract.label}{where})")]])


def extract_rows(results):
    """Рядки таблиці одного витягу: спершу зміни, потім дрібне. results - [PointResult]."""
    rows, small, by_key = [], [], {}

    def add(row, point, name, key=None, count=1):
        row = by_key.setdefault(key, row) if key else row
        if row not in rows:
            rows.append(row)
        row.add_place(point, name, count)

    for result in results:
        point, extract = result.point, result.extract
        if result.state == ABSENT:
            what = "цей абзац" if result.paragraphs == 1 else f"усі {count_text(result.paragraphs, 'абзац', 'абзаци', 'абзаців')}"
            add(Row([[_note("тексту з витягу немає")]], [[_note(f"скопіювати {what} з витягу {extract.label}")]]),
                point, "", (ABSENT, what))
            continue
        names = paragraph_names(extract.points[point]) if len(extract.points[point]) > 1 else {}
        for missing, group in groupby(result.findings, key=lambda finding: finding.kind == MISSING):
            if missing:
                group = list(group)
                rows.append(_missing_row(group, names, extract))
                for finding in group:
                    rows[-1].add_place(point, names.get(finding.extract_text, ""))
                continue
            for finding in group:
                name = names.get(finding.extract_text, "")
                if finding.kind == EXTRA:
                    name = paragraph_names([finding.jbd_text])[finding.jbd_text]
                    add(Row([[(_short(finding.jbd_text), "old")]], [[_note("прибрати: у витязі цього абзацу немає")]]), point, name)
                if finding.kind == MOVED:
                    place = f"стоїть у пункті {finding.found_place}: " if finding.found_place else "стоїть до пункту 4: "
                    add(Row([[_note(place), (_short(finding.jbd_text), "old")]], [[_note(f"перенести в пункт {point}")]]), point, name)
                texts = [change for change in finding.changes if change.kind == TEXT]
                total = sum(change.count for change in texts)
                if len(texts) > (1 if _mostly_changed(result) else _MANY_CHANGES):
                    add(_text_row(texts, _CONTEXT_OF_MANY, f"змінено в {count_text(total, 'місці', 'місцях', 'місцях')}"), point, name)
                    texts = []
                for change in texts + [change for change in finding.changes if change.kind in (RANK, REMOVE, ADD, ORDER)]:
                    add(_change_row(change), point, name, change.key, change.count)
                small += [(point, name, change) for change in finding.changes if change.kind in SMALL]
    return rows + _small_rows(small)


def different_count(result):
    """Скільки абзаців витягу в ЖБД інші (не лише дрібним) або їх немає."""
    return sum(1 for finding in result.findings if finding.kind != EXTRA and not finding.small)


def _mostly_changed(result):
    return (result.state != ABSENT and result.paragraphs > _MANY_CHANGES
            and different_count(result) >= _MOSTLY_CHANGED * result.paragraphs)


def advice(results):
    """Де простіше замінити весь текст, ніж правити окремі слова."""
    points = [result.point for result in results if _mostly_changed(result)]
    if not points:
        return ""
    where = ("пункті " if len(points) == 1 else "пунктах ") + " і ".join(map(str, points))
    return f"У {where} відрізняються майже всі абзаци: простіше замінити їх текстом із витягу, ніж правити окремі слова."
