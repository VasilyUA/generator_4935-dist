"""Сторінка погодження ("ПОГОДЖЕНО:") - остання сторінка рапорту на особовий
склад, рапорту командира/ТВО і рапорту змін. Хто погоджує - таблиця
"Погодження рапорту" книги налаштувань (constants.REPORT_APPROVALS): на
кожен рядок - блок

    ПОГОДЖЕНО:
    <посада>                              (з вирівнюванням по ширині)
    <звання>                    <Ім'я ПРІЗВИЩЕ>

і два порожні рядки між блоками.

Сторінка - зворот останнього аркуша рапорту, тож поля в неї дзеркальні до
полів рапорту (ліве - як праве рапорту, праве - як ліве; верхнє й нижнє - ті
самі), без номера сторінки, і окремим аркушем у "Рапорт подається на ...
аркушах" вона не рахується (generators/word_finalize.py, exclude_last_section)."""
from docx.enum.section import WD_SECTION
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Cm

from formatting.docx_utils import add_paragraph_with_style

APPROVALS_HEADING = "ПОГОДЖЕНО:"
_FONT_SIZE = 14
_NO_BREAK_SPACE = " "
# Тире не починає рядок: пробіл перед ним - нерозривний, тож слово перед тире
# переноситься разом з ним ("...підтримки" / "персоналу – начальник ...").
_DASHES = ("–", "—", "-")
# Ім'я та прізвище - з цієї позиції від лівого поля (табуляція після звання).
NAME_TAB_STOP = Cm(12.2)
_BLANK_LINES_BETWEEN_BLOCKS = 2


def _keep_dash_with_previous_word(text):
    for dash in _DASHES:
        text = text.replace(f" {dash} ", f"{_NO_BREAK_SPACE}{dash} ")
    return text


def _add_approvals_section(doc):
    previous = doc.sections[-1]
    section = doc.add_section(WD_SECTION.NEW_PAGE)
    section.page_width, section.page_height = previous.page_width, previous.page_height
    section.top_margin, section.bottom_margin = previous.top_margin, previous.bottom_margin
    section.left_margin, section.right_margin = previous.right_margin, previous.left_margin
    # Номер сторінки рапорту (основний колонтитул) тут не потрібен: на першій
    # сторінці секції - власний, порожній колонтитул.
    section.different_first_page_header_footer = True
    section.first_page_header.is_linked_to_previous = False
    return section


def add_approvals_page(doc, approvals):
    """approvals - [{"position", "rank", "name"}, ...] у порядку на сторінці.
    Порожньо - сторінка не додається. Повертає True, якщо сторінку додано."""
    if not approvals:
        return False

    _add_approvals_section(doc)
    for index, approval in enumerate(approvals):
        if index:
            for _ in range(_BLANK_LINES_BETWEEN_BLOCKS):
                add_paragraph_with_style(doc, "", font_size=_FONT_SIZE, alignment=WD_ALIGN_PARAGRAPH.LEFT)
        add_paragraph_with_style(doc, APPROVALS_HEADING, font_size=_FONT_SIZE, alignment=WD_ALIGN_PARAGRAPH.LEFT)
        # Новий рядок у посаді (Alt+Enter у книзі) - окремий абзац, як у зразку:
        # рядок перед ним не розтягується по ширині.
        for line in str(approval.get("position", "")).split("\n"):
            add_paragraph_with_style(doc, _keep_dash_with_previous_word(line.strip()), font_size=_FONT_SIZE,
                                     alignment=WD_ALIGN_PARAGRAPH.JUSTIFY)
        signature = add_paragraph_with_style(
            doc, f"{approval.get('rank', '')}\t{approval.get('name', '')}", font_size=_FONT_SIZE,
            alignment=WD_ALIGN_PARAGRAPH.LEFT,
        )
        signature.paragraph_format.tab_stops.add_tab_stop(NAME_TAB_STOP)
    return True
