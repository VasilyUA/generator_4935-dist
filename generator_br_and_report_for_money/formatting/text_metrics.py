"""Скільки місця займе текст шрифтом Times New Roman у документі Word - щоб
заздалегідь, без самого Word, підібрати шрифт і ширини колонок таблиці, з якими
аркуш доведення вміщується на одну сторінку (formatting/acquaintance_sheet.py).

Ширини літер - з файлу шрифту Times New Roman (одиниць на 2048 одиниць кегля);
перенос рядка - як у Word: по пробілах і після дефіса, задовге слово - по літерах."""
import math
import re

_UNITS_PER_EM = 2048
_WIDTH_GROUPS = {
    369: "'", 512: " .,", 569: "іїijlt/:;", 682: "ІЇIfr-ʼ’`()![]", 719: "ґ", 797: "Js", 809: "з", 836: '"',
    840: "г", 879: "єэ", 895: "т", 909: "аесёacez?", 922: "Ґ", 934: "ь", 942: "я", 967: "в", 983: "{}",
    995: "к", 1022: "л", 1024: "орухbdghknopquvxy0123456789–«»*_#", 1026: "З", 1030: "ч", 1042: "бд",
    1059: "ъ", 1096: "ийнпц", 1139: "РFPS", 1155: "+<>=", 1176: "БЬ", 1184: "Г", 1251: "ЕТЁELTZ",
    1296: "м", 1327: "ф", 1331: "Ч", 1352: "ЄЭ", 1366: "ВКСЯBCR", 1376: "ы", 1389: "Л", 1397: "Д",
    1415: "ж", 1446: "Ъ", 1450: "У", 1479: "АИЙНОПХЦADGHKNOQUVXYw", 1530: "ю", 1577: "шщ", 1593: "m&",
    1618: "Ф", 1706: "%", 1786: "Ы", 1821: "МM", 1835: "Ж", 1886: "@", 1933: "W", 1954: "№", 2048: "—",
    2066: "ШЩ", 2105: "Ю",
}
_WIDTHS = {char: width for width, chars in _WIDTH_GROUPS.items() for char in chars}
_UNKNOWN_WIDTH = 1024  # літера, якої немає в таблиці, - як цифра
# Одинарний інтервал Times New Roman - 1,15 кегля (12 пт - 13,8 пт).
LINE_HEIGHT = 1.15
CM_PER_PT = 2.54 / 72
# Word ставить літери з округленням, і рядок у ньому буває трохи ширший за суму
# ширин з файлу шрифту (слово "впритул" Word уже рве): із запасом 3 % слово не
# розірветься, а рядків за розрахунком - не менше, ніж у Word.
_SLACK = 1.03
_CM_PER_UNIT_PT = CM_PER_PT * _SLACK / _UNITS_PER_EM


def _units(text):
    return sum(_WIDTHS.get(char, _UNKNOWN_WIDTH) for char in text)


def text_width_cm(text, size_pt):
    """Ширина рядка text (см) кеглем size_pt."""
    return _units(text) * size_pt * _CM_PER_UNIT_PT


def line_height_cm(size_pt):
    """Висота рядка (см) одинарного інтервалу кеглем size_pt."""
    return size_pt * LINE_HEIGHT * CM_PER_PT


def _pieces(word):
    """Частини слова, між якими Word може перенести рядок: після дефіса."""
    return re.findall(r"[^-]*-|[^-]+", word)


class Text:
    """Текст із наперед порахованими ширинами частин (кегль 1 пт) - щоб швидко
    рахувати рядки за різних ширин і кеглів."""

    def __init__(self, text):
        self.paragraphs = [[[_units(piece) for piece in _pieces(word)] for word in line.split()]
                           for line in str(text or "").split("\n")]

    def longest_piece_cm(self, size_pt):
        """Найширша частина, яку не можна перенести (см): вужча колонка розірве слово."""
        widths = [piece for words in self.paragraphs for word in words for piece in word]
        return max(widths, default=0) * size_pt * _CM_PER_UNIT_PT

    def one_line_cm(self, size_pt):
        """Ширина найдовшого абзацу одним рядком (см)."""
        space = _units(" ")
        widths = [sum(sum(word) for word in words) + space * max(len(words) - 1, 0) for words in self.paragraphs]
        return max(widths, default=0) * size_pt * _CM_PER_UNIT_PT

    def lines(self, width_cm, size_pt):
        """Скільки рядків займе текст у ширині width_cm кеглем size_pt."""
        limit = width_cm / (size_pt * _CM_PER_UNIT_PT)
        space = _units(" ")
        total = 0
        for words in self.paragraphs:
            lines, current = 1, 0
            for word in words:
                for index, piece in enumerate(word):
                    gap = space if index == 0 and current else 0
                    if current + gap + piece <= limit:
                        current += gap + piece
                        continue
                    if current:
                        lines += 1
                    if piece > limit:  # частина ширша за колонку - Word рве її по літерах
                        lines += math.ceil(piece / limit) - 1
                        current = piece - (math.ceil(piece / limit) - 1) * limit
                    else:
                        current = piece
            total += lines
        return max(total, 1)
