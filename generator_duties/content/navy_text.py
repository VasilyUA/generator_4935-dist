"""Морські вставки в тексті Статуту внутрішньої служби. Статут спільний для
всіх видів ЗСУ, тож поруч із ротою й батальйоном він називає корабель і
корабельні звання: "роти (корабля)", "(на кораблі - …)", "військової
частини, корабля (підрозділу)", "(полку, корабля 1 і 2 рангу, окремого
батальйону)", "майори, капітани 3 рангу, підполковники", "контр-адмірали".
Підрозділу, що не служить на кораблі, вони зайві - drop_navy їх прибирає
(налаштування → «Прибирати з тексту Статуту корабель і ранги»)."""
import re

from content.docx_text import clean_text

_SHIP = r"корабе\w*|корабл\w*"
# Корабельні (морські) звання: капітан 3 рангу, капітан-лейтенант, коммодор, адмірали.
_NAVAL_RANK = (r"капітан\w*\s+\d(?:\s*(?:і|й|та|,)\s*\d)*\s+рангу|капітан-лейтенант\w*|коммодор\w*"
               r"|(?:контр-|віце-)?адмірал\w*")
_NAVAL_RE = re.compile(rf"(?<![\w-])(?:{_SHIP}|{_NAVAL_RANK})", re.IGNORECASE)
_GROUP_RE = re.compile(r"\s*\(([^()]*)\)")
# ", корабля (підрозділу)", ", на кораблі (у підрозділі)", ", кораблем (підрозділом)".
_INLINE_SHIP_RE = re.compile(rf",\s+(?:на\s+|у\s+|в\s+)?(?:{_SHIP})(?=\s*[(,;.:])", re.IGNORECASE)
# Звання в переліку: "майори, капітани 3 рангу, підполковники" / "генерали, адмірали - для …".
_RANK_ITEM_RE = re.compile(rf",\s*(?:{_NAVAL_RANK})(?=\s*[,;.:]|\s+[-–])", re.IGNORECASE)
_FIRST_RANK_ITEM_RE = re.compile(rf"(?<![\w-])(?:{_NAVAL_RANK}),\s*", re.IGNORECASE)
_SPACE_BEFORE_PUNCTUATION_RE = re.compile(r"\s+([,;.:)])")


def has_navy(text):
    return bool(_NAVAL_RE.search(text or ""))


def _group(match):
    """Дужки з морським уточненням: усе уточнення морське ("(корабля)",
    "(на кораблі - …)") - прибирається цілком; перелік ("(полку, корабля 1 і
    2 рангу, окремого батальйону)") - лише морські пункти."""
    inner = match.group(1)
    if not has_navy(inner):
        return match.group(0)
    items = [item.strip() for item in inner.split(",")]
    if has_navy(items[0]) or re.search(r"\s[-–]\s", inner):
        return ""
    kept = [item for item in items if item and not has_navy(item)]
    return f" ({', '.join(kept)})" if kept else ""


def drop_navy(text):
    """Текст без корабля й корабельних звань (решта - дослівно)."""
    if not has_navy(text):
        return text
    result = _GROUP_RE.sub(_group, text)
    result = _INLINE_SHIP_RE.sub("", result)
    result = _RANK_ITEM_RE.sub("", result)
    result = _FIRST_RANK_ITEM_RE.sub("", result)
    return _SPACE_BEFORE_PUNCTUATION_RE.sub(r"\1", clean_text(result))
