"""Чим відрізняються два абзаци - ЖБД і витягу з ЖБД.

Порівнюються слова, а людина (звання й ПІБ) - одне ціле: "прибрати солдата
ПЕРШОГО", а не уривки його імені. Різне написання того самого - лапки «» і "",
апострофи, тире, зайві пробіли - різницею не є. Відмінності лише у великих
літерах чи розділових знаках збираються окремо (LETTERS, SIGNS): змісту вони не
міняють, а поміж справжніх змін їх було б у кілька разів більше, ніж самих змін."""
import re
from collections import Counter
from dataclasses import dataclass, field
from difflib import SequenceMatcher

_INVISIBLE_RE = re.compile("[\u00ad\u200b\ufeff]")
_SPACES_RE = re.compile(r"\s+")
# Знак на знак: довжина тексту не міняється, тож місце слова в обох текстах те саме.
_SAME_SIGNS = str.maketrans({
    "’": "'", "ʼ": "'", "‘": "'", "`": "'", "´": "'",
    "«": '"', "»": '"', "“": '"', "”": '"', "„": '"', "‟": '"',
    "–": "-", "—": "-", "‒": "-", "―": "-", "‑": "-", "‐": "-", "−": "-",
})

# Слово або число (дата "05.11.2026" і час "09.00" - одне ціле); "40обрмп" - те
# саме, що "40 обрмп".
_WORD_RE = re.compile(r"\d+(?:[.,:]\d+)*|\w+(?:['\-]\w+)*")
_RANK = (r"(?i:солдат|матрос|рядов|рекрут|старш|молодш|головн|штаб-|майстер-|сержант|прапорщик|мічман|лейтенант|капітан"
         r"|майор|підполковник|полковник|бригадн|генерал|адмірал|командор|медичн|служб|юстиц)[а-яіїєґ'\-]*")
_NAME = r"[А-ЯІЇЄҐ][а-яіїєґ'\-]+"
# ПРІЗВИЩЕ великими літерами або, якщо ні, три слова, останнє з яких - по батькові.
_PERSON_RE = re.compile(
    rf"(?P<rank>(?:(?:{_RANK}|[1-3] рангу) )*)"
    rf"(?P<pib>[А-ЯІЇЄҐ][А-ЯІЇЄҐ'\-]+ {_NAME} {_NAME}(?: (?:[Оо]гли|[Оо]глу|[Кк]изи))?"
    rf"|{_NAME} {_NAME} [А-ЯІЇЄҐ][а-яіїєґ'\-]*(?:ич|вна)(?![а-яіїєґ'\-]))"
)

TEXT = "text"            # інші слова
RANK = "rank"            # та сама людина, інше звання
REMOVE = "remove"        # люди, яких у витязі немає
ADD = "add"              # люди, яких немає в ЖБД
ORDER = "order"          # ті самі люди, але в іншому місці списку
LETTERS = "letters"      # лише великі чи малі літери
SIGNS = "signs"          # лише розділові знаки
SMALL = (LETTERS, SIGNS)

# Зміни, між якими не більше стількох однакових слів, - одна зміна ("ПВ "А", ВП
# "Б"" замість кількох уривків по слову).
_JOIN_WORDS = 3
# Слова поруч зі знаком, які належать до слова: №10, "ПЕРША", (ХАБ).
_BEFORE, _AFTER = '№"(', '")%'


def shown(text):
    """Текст, як у файлі, лише без невидимих знаків і зайвих пробілів."""
    return _SPACES_RE.sub(" ", _INVISIBLE_RE.sub("", str(text or "")).replace("…", "...")).strip()


def normalize(text):
    """shown(text) з однаковими лапками, апострофами й тире - тієї самої довжини."""
    return shown(text).translate(_SAME_SIGNS)


@dataclass
class Word:
    key: str              # за чим порівнюється (без різниці між великими й малими)
    start: int
    end: int
    rank: str = ""        # звання людини
    person: bool = False


def words(text):
    """Слова тексту по порядку; людина - одне слово (звання - окремо, у rank)."""
    text = normalize(text)
    result, position = [], 0

    def plain(end):
        result.extend(Word(match.group().casefold(), match.start(), match.end())
                      for match in _WORD_RE.finditer(text, position, end))

    for match in _PERSON_RE.finditer(text):
        plain(match.start())
        result.append(Word(match.group("pib").casefold(), match.start(), match.end(),
                           match.group("rank").strip().casefold(), True))
        position = match.end()
    plain(len(text))
    return result


def only_people(norm):
    """Чи в рядку normalize(...) самі люди (звання й ПІБ)."""
    return bool(_PERSON_RE.match(norm)) and all(word.person for word in words(norm))


@dataclass
class Change:
    """Одна відмінність: old - що в ЖБД, new - що у витязі.

    TEXT - місце зміни (_Place); як його показати - context_sides().
    RANK - [(звання, ПІБ)]. REMOVE, ADD, ORDER - [(людина, після кого стоїть у списку)].
    LETTERS - слово. SIGNS - слово зі знаком і наступне слово."""
    kind: str
    old: object
    new: object
    key: tuple            # однаковий ключ - та сама зміна (в іншому абзаці чи пункті)
    count: int = 1        # у скількох місцях абзацу
    more: list = field(default_factory=list)   # TEXT: решта місць - [(old, new)]


@dataclass
class _Text:
    """Абзац, розібраний на слова."""
    text: str
    norm: str = ""
    words: list = field(default_factory=list)

    def __post_init__(self):
        self.text = shown(self.text)
        self.norm = normalize(self.text)
        self.words = words(self.text)

    def edges(self, first, last):
        """(початок, кінець) слів first..last-1 разом із лапками, дужками й № біля них."""
        start, end = self.words[first].start, self.words[last - 1].end
        while start and self.norm[start - 1] in _BEFORE:
            start -= 1
        while end < len(self.norm) and self.norm[end] in _AFTER:
            end += 1
        return start, end

    def piece(self, first, last):
        start, end = self.edges(first, last)
        return self.text[start:end]

    def signs_after(self, index):
        """Розділові знаки після слова index (-1 - перед першим словом)."""
        start = self.words[index].end if index >= 0 else 0
        end = self.words[index + 1].start if index + 1 < len(self.words) else len(self.norm)
        return self.norm[start:end].replace(" ", "")

    def between(self, index):
        """(початок, кінець) проміжку після слова index - без лапок і дужок сусідніх слів."""
        start = self.edges(index, index + 1)[1] if index >= 0 else 0
        return start, max(start, self.edges(index + 1, index + 2)[0]) if index + 1 < len(self.words) else len(self.norm)

    def gap(self, index):
        """Розділові знаки проміжку після слова index."""
        start, end = self.between(index)
        return self.norm[start:end].strip()

    def joint(self, index):
        """Слово index зі знаками після нього й наступним словом (якщо то не людина)."""
        start = 0
        if index >= 0:
            start = self.norm.rfind(" ", self.words[index].start, self.words[index].end) + 1 or self.edges(index, index + 1)[0]
        following = self.words[index + 1] if index + 1 < len(self.words) else None
        end = len(self.text) if following is None else following.start if following.person else self.edges(index + 1, index + 2)[1]
        return self.text[start:end].strip()


@dataclass
class _Place:
    """Місце зміни в абзаці: слова first..last-1; changed - номери тих, що інші, signs -
    номери слів, після яких інший розділовий знак."""
    text: _Text
    first: int
    last: int
    changed: set
    signs: set


def _marked(text, first, last, changed, signs):
    """[(шматок, чи відрізняється)] слів first..last-1. Проміжок між двома зміненими
    словами - теж змінений: підсвічується фраза, а не кожне слово окремо."""
    parts = []   # [початок, кінець, чи відрізняється]

    def add(start, end, differs):
        if start < end and parts and parts[-1][2] == differs:
            parts[-1][1] = end
        elif start < end:
            parts.append([start, end, differs])

    for index in range(first if first else -1, last):
        if index >= 0:
            start, end = text.edges(index, index + 1)
            add(max(start, parts[-1][1] if parts else 0), end, index in changed)
        start, end = text.between(index)
        if index + 1 == last < len(text.words):
            break   # далі текст урізано
        left, right = index in changed, index + 1 in changed
        gap = text.text[start:end]
        if left and right or index not in signs or not gap.strip():
            add(start, end, left and right)
            continue
        signs_start, signs_end = end - len(gap.lstrip()), start + len(gap.rstrip())
        add(start, start if left else signs_start, False)
        add(start if left else signs_start, end if right else signs_end, True)
        add(end if right else signs_end, end, False)
    return [(text.text[start:end], differs) for start, end, differs in parts]


def _context(text, first, last, size):
    """(перше, останнє слово) з size сусідніми словами з кожного боку. Людина - це
    вже кілька слів, тож за нею сусідів більше не треба."""
    start, end = first, last
    while start > 0 and first - start < size and not (start < first and text.words[start].person):
        start -= 1
    while end < len(text.words) and end - last < size and not (end > last and text.words[end - 1].person):
        end += 1
    return start, end


def context_sides(places, size):
    """Зміни TEXT одного абзацу разом із size сусідніми словами: ([(шматок ЖБД, чи
    відрізняється)], [... витягу]). places - [(old, new)] цих змін; "..." - де текст
    урізано."""
    return tuple(_side([place[index] for place in places], size) for index in (0, 1))


def _side(places, size):
    text = places[0].text
    changed, signs = (set().union(*sets) for sets in zip(*((place.changed, place.signs) for place in places)))
    spans = []
    for place in sorted(places, key=lambda place: (place.first, place.last)):
        start, end = _context(text, place.first, place.last, size)
        if spans and start <= spans[-1][1] + 1:   # пропускати одне слово немає сенсу
            spans[-1][1] = max(end, spans[-1][1])
        else:
            spans.append([start, end])
    pieces = [("... ", False)] if spans[0][0] > 0 else []
    for index, (start, end) in enumerate(spans):
        pieces += ([(" ... ", False)] if index else []) + _marked(text, start, end, changed, signs)
    if spans[-1][1] < len(text.words):
        pieces.append(("\u00a0...", False))   # нерозривний пробіл, щоб "..." не лишилось саме в рядку
    return pieces


def _joined(blocks):
    """Зміни (i1, i2, j1, j2), між якими лише кілька однакових слів, - разом."""
    joined = []
    for i1, i2, j1, j2 in blocks:
        if joined and i1 - joined[-1][1] <= _JOIN_WORDS and j1 - joined[-1][3] <= _JOIN_WORDS:
            i0, _i, j0, _j, inner = joined[-1]
            joined[-1] = (i0, i2, j0, j2, inner + [(i1, i2, j1, j2)])
        else:
            joined.append((i1, i2, j1, j2, [(i1, i2, j1, j2)]))
    return joined


def _signs_near(old, new, i1, i2, j1, j2):
    """Слова, після яких біля зміни інший розділовий знак: (номери в old, номери в new)."""
    old_before, old_after, new_before, new_after = old.gap(i1 - 1), old.gap(i2 - 1), new.gap(j1 - 1), new.gap(j2 - 1)
    if i1 < i2 and j1 < j2:
        differs = [(old_before != new_before, i1 - 1, j1 - 1), (old_after != new_after, i2 - 1, j2 - 1)]
        return {i for flag, i, _j in differs if flag}, {j for flag, _i, j in differs if flag}
    # Слова лише зайві або лише дописані - знак до них чи після них належить до них.
    if i1 == i2:
        return ((set(), {j2 - 1}) if old_before == new_before else (set(), {j1 - 1}) if old_before == new_after
                else ({i1 - 1}, {j1 - 1, j2 - 1}))
    return (({i2 - 1}, set()) if new_before == old_before else ({i1 - 1}, set()) if new_before == old_after
            else ({i1 - 1, i2 - 1}, {j1 - 1}))


def _text_changes(old, new, blocks):
    changes = {}
    for i1, i2, j1, j2, inner in _joined(blocks):
        old_changed = {i for a, b, _c, _d in inner for i in range(a, b)}
        new_changed = {j for _a, _b, c, d in inner for j in range(c, d)}
        # Майже все інше - підсвітити все: поодинокі випадкові збіги (ВП, та) лише заважають.
        if len(old_changed) * 2 >= i2 - i1 and len(new_changed) * 2 >= j2 - j1 and len(inner) > 1:
            old_changed, new_changed, inner = set(range(i1, i2)), set(range(j1, j2)), [(i1, i2, j1, j2)]
        old_signs, new_signs = (set().union(*sets) for sets in zip(*(_signs_near(old, new, *block) for block in inner)))
        place = _Place(old, i1, i2, old_changed, old_signs), _Place(new, j1, j2, new_changed, new_signs)
        key = (TEXT, *(tuple((word.rank, word.key) for word in side.text.words[side.first:side.last])
                       + tuple((index - side.first, side.text.gap(index)) for index in sorted(side.signs)) for side in place))
        if key in changes:
            changes[key].count += 1
            changes[key].more.append(place)
        else:
            changes[key] = Change(TEXT, *place, key)
    return list(changes.values())


def _previous_person(text, index):
    """Після кого в списку стоїть людина (або "" - вона перша)."""
    return text.piece(index - 1, index) if index and text.words[index - 1].person else ""


def _people(text, indexes):
    return [(text.piece(index, index + 1), _previous_person(text, index)) for index in indexes]


def _ranks(text, indexes):
    """[(звання, ПІБ)] людей із номерами слів indexes."""
    people = [text.words[index] for index in indexes]
    return [(text.text[person.start:person.start + len(person.rank)] or "без звання",
             text.text[person.start + len(person.rank):person.end].strip()) for person in people]


def _people_changes(old, new, blocks, ranks):
    """Зміни у списках людей: інше звання, кого прибрати, кого дописати, хто не на
    своєму місці. ranks - [(i, j)] - ті самі люди з іншим званням."""
    changes = []

    def add(kind, old_indexes, new_indexes, details=_people):
        if old_indexes or new_indexes:
            sides = details(old, old_indexes), details(new, new_indexes)
            words_of_key = [(text.words[index].rank, text.words[index].key)
                            for text, indexes in ((old, old_indexes), (new, new_indexes)) for index in indexes]
            changes.append(Change(kind, *sides, (kind, *words_of_key)))

    removed = [i for i1, i2, _j1, _j2 in blocks for i in range(i1, i2)]
    added = [j for _i1, _i2, j1, j2 in blocks for j in range(j1, j2)]
    moved = {old.words[i].key for i in removed} & {new.words[j].key for j in added}
    add(RANK, [i for i, _j in ranks], [j for _i, j in ranks], _ranks)
    add(REMOVE, [i for i in removed if old.words[i].key not in moved], [])
    add(ADD, [], [j for j in added if new.words[j].key not in moved])
    add(ORDER, [i for i in removed if old.words[i].key in moved], [j for j in added if new.words[j].key in moved])
    return changes


def _small_changes(old, new, pairs):
    """Великі літери й розділові знаки біля слів, які в обох текстах ті самі."""
    letters, signs, examples = Counter(), Counter(), {}
    following = set(pairs) | {(len(old.words), len(new.words))}
    for i, j in pairs:
        old_word, new_word = old.words[i], new.words[j]
        if old_word.rank == new_word.rank and old.norm[old_word.start:old_word.end] != new.norm[new_word.start:new_word.end]:
            letters[old.piece(i, i + 1), new.piece(j, j + 1)] += 1
    for i, j in [(-1, -1), *pairs]:
        if (i + 1, j + 1) in following:
            pair = old.signs_after(i), new.signs_after(j)
            if pair[0] != pair[1]:
                without_quotes = tuple(side.replace('"', "") for side in pair)
                pair = without_quotes if without_quotes[0] != without_quotes[1] else pair
                signs[pair] += 1
                examples.setdefault(pair, (old.joint(i), new.joint(j)))
    return ([Change(LETTERS, *pair, (LETTERS, *pair), count) for pair, count in letters.items()]
            + [Change(SIGNS, *examples[pair], (SIGNS, *pair), count) for pair, count in signs.items()])


def changes_between(old_text, new_text):
    """[Change] - чим абзац витягу new_text відрізняється від абзацу ЖБД old_text.
    Порожній список - абзаци однакові."""
    old, new = _Text(old_text), _Text(new_text)
    matcher = SequenceMatcher(None, [word.key for word in old.words], [word.key for word in new.words], autojunk=False)
    text_blocks, people_blocks, pairs = [], [], []
    for tag, i1, i2, j1, j2 in matcher.get_opcodes():
        if tag == "equal":
            pairs += zip(range(i1, i2), range(j1, j2))
        elif all(word.person for word in old.words[i1:i2] + new.words[j1:j2]):
            people_blocks.append((i1, i2, j1, j2))
        else:
            text_blocks.append((i1, i2, j1, j2))
    ranks = [(i, j) for i, j in pairs if old.words[i].rank != new.words[j].rank]
    return (_text_changes(old, new, text_blocks) + _people_changes(old, new, people_blocks, ranks)
            + _small_changes(old, new, pairs))
