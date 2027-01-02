"""Родовий відмінок звання й ПІБ для БР "вхід вихід": "здійснити переміщення
старшого сержанта ПЕТРЕНКА Івана Івановича ..." (рішення користувача:
відмінювати автоматично).

Ім'я й прізвище спершу шукаються в словнику української мови (pymorphy3 +
pymorphy3-dicts-uk): він знає більшість імен і частину прізвищ, зокрема з
чергуванням голосних в основі. Чого в словнику немає (у ньому бракує багатьох
чоловічих прізвищ: "Жнець", "Чернець" ...), - правила українського
правопису. Словнику не довіряємо в двох випадках (перевірено на реальному
обліку): чоловіче прізвище на -ів/-їв (словник дає "Лесів" - "Лесева", а
правопис - "Лесіва") і чоловіче прізвище, яке словник вважає незмінним, хоча
за закінченням воно відмінюється ("Марко" - "Марка"): тоді -
правила, а слово - у списку сумнівних. Рід - за по батькові (-ович/-івна), без нього -
за ім'ям. Звання - лише правилами: їх небагато й вони однотипні
("старшого сержанта", "капітана медичної служби", "штаб-сержанта").

Слова, відмінені правилами з неоднозначним закінченням (-ар, -ок, -ець після
короткої основи, -ина в жіночому прізвищі ...) чи ім'я, якого немає в словнику,
повертаються окремим списком - програма показує їх жовтим, щоб перевірити у Word.
Регістр зберігається: прізвище великими літерами лишається великими."""

_VOWELS = set("аеєиіїоуюя")
_APOSTROPHES = "’ʼ`'"
_HISSING = ("жа", "ча", "ша", "ща")

_analyzer = None


def _morph():
    """pymorphy3.MorphAnalyzer для української чи None (пакета немає - лише правила)."""
    global _analyzer
    if _analyzer is None:
        try:
            import pymorphy3
            _analyzer = pymorphy3.MorphAnalyzer(lang="uk")
        except Exception:  # пакет чи словник не встановлено
            _analyzer = False
    return _analyzer or None


def _from_dictionary(parse):
    """Розбір зі словника, а не здогадка за закінченням (її не беремо)."""
    stack = getattr(parse, "methods_stack", ())
    return bool(stack) and type(stack[0][0]).__name__ == "DictionaryAnalyzer"


def _dictionary_genitive(word, kind, gender):
    """Родовий відмінок word (нижній регістр) зі словника: kind - "Name" чи
    "Surn", gender - "m"/"f". None - у словнику такого слова цього роду немає."""
    morph = _morph()
    if morph is None:
        return None
    gender_grammeme = "masc" if gender == "m" else "femn"
    for parse in morph.parse(word):
        tag = parse.tag
        if kind not in tag or "nomn" not in tag or "plur" in tag or gender_grammeme not in tag:
            continue
        if not _from_dictionary(parse):
            continue
        if "Fixd" in tag:
            return word
        inflected = parse.inflect({"gent"})
        if inflected is not None:
            return inflected.word
    return None


# ---------------------------------------------------------------- правила


def _soft_ending(stem):
    """-я після голосного -> -ї (Марія - Марії), інакше -> -і (Ілля - Іллі)."""
    return stem + ("ї" if stem and stem[-1] in _VOWELS else "і")


def _masculine_noun(word):
    """Чоловічий іменник (ім'я, прізвище-іменник, звання) у родовому."""
    if word.endswith("о"):
        return word[:-1] + "а"
    if word.endswith(_HISSING):
        return word[:-1] + "і"
    if word.endswith("а"):
        return word[:-1] + "и"
    if word.endswith("я"):
        return _soft_ending(word[:-1])
    if word.endswith(("й", "ь")):
        return word[:-1] + "я"
    if word[-1] in _VOWELS:
        return word
    return word + "а"


def _feminine_noun(word):
    """Жіночий іменник (ім'я) у родовому: Олена - Олени, Марія - Марії, Любов - Любові."""
    if word.endswith(_HISSING):
        return word[:-1] + "і"
    if word.endswith("а"):
        return word[:-1] + "и"
    if word.endswith("я"):
        return _soft_ending(word[:-1])
    if word.endswith("ь"):
        return word[:-1] + "і"
    if word[-1] in _VOWELS:
        return word
    return word + "і"


_MASCULINE_PATRONYMIC_ENDINGS = ("ич", "іч", "їч")
_MASCULINE_NAME_EXCEPTIONS = {"ігор": "ігоря", "федір": "федора", "сидір": "сидора", "яків": "якова", "лев": "лева"}


def _masculine_surname(word):
    """(родовий, чи сумнівно) чоловічого прізвища за правилами."""
    if word.endswith("ий"):
        return word[:-2] + "ого", False
    if word.endswith("ой"):
        return word[:-2] + "ого", True
    if word.endswith("ій"):
        return word[:-1] + "я", word.endswith("ній")
    if word.endswith("єць"):
        return word[:-3] + "йця", True
    if word.endswith("лець"):
        return word[:-4] + "льця", False
    if word.endswith("ець"):
        # Купець - Купця; коротка основа (Жнець, Чернець) - по-різному.
        return word[:-3] + "ця", len(word) <= 5
    if word.endswith(("ів", "їв")):
        # Іванів - Іваніва (так і в словнику), хоча трапляється й Іванова.
        return word + "а", True
    if word.endswith(("чок", "шок", "жок")):
        return word[:-2] + "ка", True
    if word.endswith("ок"):
        return word + "а", True
    if word.endswith(("ар", "ир")):
        # Гарбар - Гарбара, але Пушкар - Пушкаря.
        return word + "а", True
    if len(word) > 2 and word[-1] not in _VOWELS and word[-1] not in "йь" and word[-2] == "і" \
            and not word.endswith(("ін", "їн")):
        # Чергування і - о/е (Нечипір - Нечипора) правилом не вгадати.
        return word + "а", True
    return _masculine_noun(word), False


def _feminine_surname(word):
    """(родовий, чи сумнівно) жіночого прізвища за правилами: прикметникові
    (-ська, -ова, -іна) - на -ої, на -а/-я - як іменник, решта - незмінні."""
    if word.endswith(("ська", "цька", "зька", "ова", "ева", "єва", "іна", "їна")):
        return word[:-1] + "ої", False
    if word.endswith("ина"):
        # Кузьмина - Кузьминої, але Калина - Калини.
        return word[:-1] + "ої", True
    if word.endswith("ня"):
        return word[:-1] + "ьої", True
    if word.endswith(("а", "я")):
        return _feminine_noun(word), False
    return word, False


# ---------------------------------------------------------------- регістр і апостроф


def _with_case(template, word):
    if template.isupper():
        return word.upper()
    if template[:1].isupper():
        return word[:1].upper() + word[1:]
    return word


def _decline_word(word, decline):
    """Відмінює слово (кожну частину через дефіс окремо) функцією
    decline(нижній регістр) -> (родовий, чи сумнівно), зберігаючи регістр і
    апостроф. -> (слово в родовому, чи сумнівно)."""
    apostrophe = next((char for char in word if char in _APOSTROPHES), None)
    parts, doubtful = [], False
    for part in word.split("-"):
        if not part:
            parts.append(part)
            continue
        plain = part.lower()
        for char in _APOSTROPHES:
            plain = plain.replace(char, "'")
        declined, uncertain = decline(plain)
        if apostrophe:
            declined = declined.replace("'", apostrophe)
        parts.append(_with_case(part, declined))
        doubtful = doubtful or uncertain
    return "-".join(parts), doubtful


# ---------------------------------------------------------------- рід


def _gender(first_name, patronymic):
    """("m"/"f", чи сумнівно) - за по батькові, без нього - за ім'ям."""
    ending = patronymic.lower()
    if ending.endswith(_MASCULINE_PATRONYMIC_ENDINGS):
        return "m", False
    if ending.endswith("на"):
        return "f", False
    morph = _morph()
    if morph is not None and first_name:
        for parse in morph.parse(first_name.lower()):
            if "Name" in parse.tag and "nomn" in parse.tag and _from_dictionary(parse):
                if "masc" in parse.tag:
                    return "m", False
                if "femn" in parse.tag:
                    return "f", False
    return ("f" if first_name.lower().endswith(("а", "я")) else "m"), True


# ---------------------------------------------------------------- відкрите


def genitive_rank(rank):
    """Звання в родовому, малими літерами: прикметники до першого іменника
    (-ий -> -ого), сам іменник (сержант - сержанта, старшина - старшини), далі -
    без змін ("капітан медичної служби" - "капітана медичної служби")."""
    result, noun_done = [], False
    for word in " ".join(str(rank or "").split()).lower().split():
        if noun_done or word.endswith("."):
            result.append(word)
            continue
        head, _dash, last = word.rpartition("-")
        if last.endswith("ий"):
            last = last[:-2] + "ого"
        elif last.endswith("ій"):
            last = last[:-2] + "ього"
        else:
            last = _masculine_noun(last)
            noun_done = True
        result.append(f"{head}-{last}" if head else last)
    return " ".join(result)


def genitive_pib(pib):
    """("ПРІЗВИЩЕ Ім'я По-батькові" у родовому, [сумнівні слова]). ПІБ - як в
    ОБЛІК.xlsx: прізвище першим словом."""
    words = str(pib or "").split()
    if not words:
        return "", []
    surname, first_name = words[0], words[1] if len(words) > 1 else ""
    patronymic = words[2] if len(words) > 2 else ""
    gender, gender_doubtful = _gender(first_name, patronymic)
    doubtful = []

    def surname_rule(plain):
        if gender == "m" and plain.endswith(("ів", "їв")):
            return _masculine_surname(plain)
        found = _dictionary_genitive(plain, "Surn", gender)
        if found is not None and gender == "m" and found == plain:
            # Незмінне за словником, але чоловічі прізвища на приголосний, -о, -й
            # відмінюються: правила, і слово - на перевірку.
            declined, _uncertain = _masculine_surname(plain)
            return declined, declined != plain
        if found is not None:
            return found, False
        return (_masculine_surname if gender == "m" else _feminine_surname)(plain)

    def first_name_rule(plain):
        found = _dictionary_genitive(plain, "Name", gender)
        if found is not None:
            return found, False
        if gender == "m":
            if plain in _MASCULINE_NAME_EXCEPTIONS:
                return _MASCULINE_NAME_EXCEPTIONS[plain], False
            if plain.endswith("ий"):
                return plain[:-2] + "ого", True
            # Богдан - Богдана, Микола - Миколи, Юрій - Юрія: однозначно; сумнівне -
            # чергування і в останньому складі (як Федір - Федора).
            alternation = len(plain) > 2 and plain[-2] == "і" and plain[-1] not in _VOWELS and plain[-1] not in "йь"
            return _masculine_noun(plain), alternation
        return _feminine_noun(plain), not plain.endswith(("а", "я"))

    def patronymic_rule(plain):
        if gender == "m":
            return (plain + "а", False) if plain.endswith(_MASCULINE_PATRONYMIC_ENDINGS) else (plain, True)
        return (plain[:-1] + "и", False) if plain.endswith("а") else (plain, True)

    result = []
    for word, rule in ((surname, surname_rule), (first_name, first_name_rule), (patronymic, patronymic_rule)):
        if not word:
            continue
        declined, uncertain = _decline_word(word, rule)
        result.append(declined)
        if uncertain or gender_doubtful:
            doubtful.append(word)
    result.extend(words[3:])
    return " ".join(result), doubtful


def genitive_person(rank, pib):
    """("звання ПІБ" у родовому, [сумнівні слова ПІБ]) - для {person} у БР."""
    declined_pib, doubtful = genitive_pib(pib)
    return " ".join(part for part in (genitive_rank(rank), declined_pib) if part), doubtful


# ---------------------------------------------------------------- давальний відмінок
#
# Для абзацу, де завдання ставиться напряму військовослужбовцю ("Капітану
# ПЕТРЕНКУ Івану Івановичу до 09.00 ... переміститися ..."). Виводиться з
# родового (genitive_pib): той уже враховує словник і правила для складних
# прізвищ, а родовий і давальний мають однакову основу (Нечипора - Нечипору,
# Сергія - Сергію, Ковальського - Ковальському, Олени - Олені).

_DATIVE_ALTERNATIONS = {"г": "з", "к": "ц", "х": "с"}


def _replace_end(word, cut, ending):
    """word без cut останніх літер + ending у регістрі слова."""
    return word[:len(word) - cut] + (ending.upper() if word.isupper() else ending)


def _dative_from_genitive(genitive, nominative):
    """Давальний відмінок однієї частини слова з її родового."""
    lower = genitive.lower()
    if lower == nominative.lower():
        return genitive  # незмінне (жіноче прізвище на -о, -ук ...)
    if lower.endswith("ього"):
        return _replace_end(genitive, 4, "ьому")
    if lower.endswith("ого"):
        return _replace_end(genitive, 3, "ому")
    if lower.endswith("ьої"):
        return _replace_end(genitive, 3, "ій")
    if lower.endswith("ої"):
        return _replace_end(genitive, 2, "ій")
    if lower.endswith("и"):
        # Олени - Олені, Миколи - Миколі; г, к, х перед -і чергуються (Ольга - Ользі).
        before = lower[-2:-1]
        if before in _DATIVE_ALTERNATIONS:
            return _replace_end(genitive, 2, _DATIVE_ALTERNATIONS[before] + "і")
        return _replace_end(genitive, 1, "і")
    if lower.endswith(("і", "ї")):
        return genitive  # Марії, Іллі, Любові - так само
    if lower.endswith("я"):
        return _replace_end(genitive, 1, "ю")
    if lower.endswith("а"):
        return _replace_end(genitive, 1, "у")
    return genitive


def dative_pib(pib):
    """("ПРІЗВИЩЕ Ім'я По-батькові" у давальному, [сумнівні слова]) - з
    родового (genitive_pib), сумнівні слова ті самі."""
    words = str(pib or "").split()
    genitive, doubtful = genitive_pib(pib)
    result = []
    for nominative, declined in zip(words, genitive.split()):
        parts = [
            _dative_from_genitive(gen_part, nom_part) if gen_part else gen_part
            for nom_part, gen_part in zip(nominative.split("-"), declined.split("-"))
        ]
        result.append("-".join(parts))
    return " ".join(result), doubtful


def dative_rank(rank):
    """Звання в давальному, малими літерами: прикметники до першого іменника
    (-ий -> -ому), сам іменник (сержант - сержанту, старшина - старшині), далі -
    без змін ("капітан медичної служби" - "капітану медичної служби")."""
    result, noun_done = [], False
    for word in " ".join(str(rank or "").split()).lower().split():
        if noun_done or word.endswith("."):
            result.append(word)
            continue
        head, _dash, last = word.rpartition("-")
        if last.endswith("ий"):
            last = last[:-2] + "ому"
        elif last.endswith("ій"):
            last = last[:-2] + "ьому"
        else:
            last = _dative_from_genitive(_masculine_noun(last), last)
            noun_done = True
        result.append(f"{head}-{last}" if head else last)
    return " ".join(result)


def dative_person(rank, pib):
    """("звання ПІБ" у давальному, [сумнівні слова ПІБ]) - кому завдання напряму."""
    declined_pib, doubtful = dative_pib(pib)
    return " ".join(part for part in (dative_rank(rank), declined_pib) if part), doubtful
