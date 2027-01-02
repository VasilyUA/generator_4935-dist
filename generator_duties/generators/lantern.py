"""Ліхтарик - останній аркуш книги: скільки примірників, хто, коли й на якому АРМ
її надрукував. Рядки - унизу сторінки, без номера сторінки вгорі. Тексти -
НАЛАШТУВАННЯ.xlsx → «Ліхтарик (останній аркуш)»."""
from docx.enum.text import WD_ALIGN_PARAGRAPH

from content.docx_text import clean_text
from utils.docx_utils import add_paragraph_with_style, align_section_to_bottom, start_section

LANTERN_FONT_SIZE = 12
# Порядок рядків (ключі розділу lantern налаштувань); після них - дата.
LANTERN_KEYS = ("copies", "copy_1", "copy_2", "clause", "executed", "position", "person", "workstation")


def lantern_lines(lantern, created):
    """Рядки ліхтарика - лише задані; дата - з налаштувань або created (день, коли
    створено книгу). Крім дати нічого не задано - [] (аркуша з ліхтариком немає)."""
    lantern = lantern or {}
    lines = [text for key in LANTERN_KEYS if (text := clean_text(lantern.get(key, "")))]
    if not lines:
        return []
    return lines + [clean_text(lantern.get("date", "")) or f"{created:%d.%m.%Y}"]


def add_lantern(doc, lines):
    section = start_section(doc)
    section.header.is_linked_to_previous = False  # власний порожній колонтитул - без номера
    align_section_to_bottom(section)
    for line in lines:
        add_paragraph_with_style(doc, line, font_size=LANTERN_FONT_SIZE, alignment=WD_ALIGN_PARAGRAPH.LEFT)
