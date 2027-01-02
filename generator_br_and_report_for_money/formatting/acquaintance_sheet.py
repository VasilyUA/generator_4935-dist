"""Аркуш доведення в кінці кожного БР (ЩОДЕННА, ЗАВДАННЯ, застосування
безпеки, вхід вихід; витягам - ні, рішення користувача): нова сторінка,
заголовок, таблиця "Посада | Військове звання | Підпис | П.І.Б | Дата
ознайомлення" з людьми таблиці "Хто ознайомлюється" книги налаштувань, чия
скорочена посада є в шапці цього БР (рядок заступників і "КОМАНДИРУ ..."), у
порядку шапки, кілька порожніх рядків і під таблицею ліхтарик (таблиця
"Ліхтарик", елемент на рядок; порожній елемент - рядка немає). На посаду, де в
день БР штатного немає чи він не в РВЗ, - його ТВО (content/officials.py). Того,
хто підписує БР як ТВО командира батальйону, в аркуші немає, хоч його посада
(напр. ЗКБ) і є в шапці: документ і так від його імені (рішення користувача).

Увесь аркуш - на одній сторінці й у межах полів (рішення користувача):
заголовок і ліхтарик - 12 кеглем, а кегль і ширини колонок таблиці
підбираються так, щоб вона вмістилась (formatting/text_metrics.py)."""
import re
from contextlib import contextmanager
from functools import lru_cache

from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt

from constants import (
    ACQUAINTANCE_TEXTS, LANTERN_TEXTS, SEQUENCE, SEQUENCE_HIGHER_COMMANDER, SHORT_UNIT_BATTALION,
    SHORT_UNIT_BRIGADE,
)
from content.entry_exit import pib_key
from content.officials import Officials, current_officials, officials_in_use
from formatting.docx_utils import _set_paragraph_mark_font, add_paragraph_with_style, create_table
from formatting.text_metrics import CM_PER_PT, Text, line_height_cm, text_width_cm
from utils.date_utils import to_date
from utils.logging_utils import print_yellow
from utils.project_settings import LANTERN_TEXT_SETTINGS

_FONT = "Times New Roman"
_TEXT_SIZE = 12  # заголовок, підзаголовок, ліхтарик
# Кеглі таблиці від більшого: перший, з яким аркуш уміщується на сторінку.
_TABLE_SIZES = (12, 11.5, 11, 10.5, 10, 9.5, 9, 8.5, 8)
_CELL_PADDING_CM = 2 * 108 / 567  # ліве й праве поле клітинки стилю "Table Grid"
_BORDER_CM = 0.5 * CM_PER_PT  # лінія між рядками таблиці
_SAFETY_CM = 0.6  # запас на неточність розрахунку - приблизно рядок
_MIN_SIGNATURE_CM = 1.9  # місце для підпису
_MIN_DATE_CM = 2.4  # місце, щоб вписати дату
_MAX_ONE_LINE_RANK_CM = 3.6  # ширше - звання переноситься (напр. "старший / лейтенант")
_PIB_STEP_CM = 0.1
_POSITION, _RANK, _SIGNATURE, _PIB, _DATE = range(5)
_FALLBACK_SHARES = (4.3, 3.1, 1.9, 4.4, 3.3)
_PLACEHOLDER_RE = re.compile(r"\{([^{}]*)\}")
_LANTERN_KEYS = [setting.key for setting in LANTERN_TEXT_SETTINGS]

# Чи вже було жовте "не вміщується на сторінку" в цьому запуску - щоб один раз.
_RUN = {"overflow_warned": False}


@contextmanager
def officials_for_run(officials):
    """На час генерації БР шапки, завдання й аркуші доведення визначають, хто на
    посадах, за officials (content/officials.Officials з рядками ОБЛІК.xlsx)."""
    previous = _RUN["overflow_warned"]
    _RUN["overflow_warned"] = False
    try:
        with officials_in_use(officials):
            yield officials
    finally:
        _RUN["overflow_warned"] = previous


def _key(text):
    return "".join(str(text or "").split()).casefold()


def _as_officials(people):
    return people if isinstance(people, Officials) else Officials(people)


def acquaintance_people(recipients, people, day=None):
    """Люди, чия скорочена посада є в recipients (шапка БР), - у порядку шапки:
    на день day - ТВО, що діє, інакше штатний (Officials.on); кілька людей з
    однією посадою - усі, у порядку таблиці. Хто сам ТВО вищої посади, а замість
    нього нікого (Officials.combining), - лише якщо не підписує цей БР і його ще
    немає в аркуші на вищій посаді. people - Officials чи рядки таблиці "Хто
    ознайомлюється" (тоді ОБЛІК невідомий: ТВО - лише на посаді без штатного)."""
    officials = _as_officials(people)
    listed = {pib_key(person.get("pib")) for recipient in recipients for person in officials.on(recipient, day)}
    chosen = []
    for recipient in recipients:
        chosen.extend(officials.on(recipient, day))
        chosen.extend(person for person in officials.combining(recipient, day)
                      if pib_key(person.get("pib")) not in listed and not officials.signs_orders(person, day))
    return chosen


def missing_recipients(recipients, people):
    """Адресати шапки, для яких у таблиці "Хто ознайомлюється" немає людини (вимкнені рядки не рахуються)."""
    known = _as_officials(people).known_shorts()
    return [recipient for recipient in recipients if _key(recipient) not in known]


def _fill(text, values):
    """Підставляє відомі написи ({unit}, {date} ...), решту тексту лишає як є."""
    return _PLACEHOLDER_RE.sub(lambda match: str(values.get(match.group(1), match.group(0))), str(text or "")).strip()


def _empty_rows(texts):
    try:
        return max(0, int(str(texts.get("AQ_EMPTY_ROWS") or "0").strip()))
    except ValueError:
        return 0


def _center(cell):
    for paragraph in cell.paragraphs:
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    properties = cell._tc.get_or_add_tcPr()
    v_align = OxmlElement("w:vAlign")
    v_align.set(qn("w:val"), "center")
    properties.append(v_align)


# ---------------------------------------------------------------- одна сторінка


def _table_height(texts, widths, size):
    line = line_height_cm(size)
    height = _BORDER_CM
    for row in texts:
        lines = max(text.lines(width - _CELL_PADDING_CM, size) for text, width in zip(row, widths))
        height += lines * line + _BORDER_CM
    return height


def _column_widths(texts, size, total):
    """(ширини колонок, висота таблиці) кеглем size у ширині total: підпис і дата -
    не вужчі за місце для них, жодне слово не рветься, звання - одним рядком, якщо
    вміщується, а решта ділиться між посадою й ПІБ так, щоб таблиця була найнижча."""
    def column(index, body_only=False):
        return [row[index] for row in (texts[1:] if body_only else texts)]

    def floor(index):
        return max(text.longest_piece_cm(size) for text in column(index)) + _CELL_PADDING_CM

    def one_line(index):
        return max((text.one_line_cm(size) for text in column(index, body_only=True)), default=0) + _CELL_PADDING_CM

    signature = max(_MIN_SIGNATURE_CM, floor(_SIGNATURE))
    date = max(_MIN_DATE_CM, floor(_DATE), text_width_cm("00.00.0000", size) + _CELL_PADDING_CM)
    rank_floor, rank_full = floor(_RANK), max(floor(_RANK), one_line(_RANK))
    position_floor, pib_floor = floor(_POSITION), floor(_PIB)
    pib_full = max(pib_floor, one_line(_PIB))
    best = None
    for rank in sorted({rank_floor, rank_full} if rank_full <= _MAX_ONE_LINE_RANK_CM else {rank_floor}):
        rest = total - signature - date - rank
        if rest < position_floor + pib_floor:
            continue
        top = min(pib_full, rest - position_floor)
        steps = int((top - pib_floor) / _PIB_STEP_CM + 1e-9)
        for pib in [*(pib_floor + step * _PIB_STEP_CM for step in range(steps + 1)), top]:
            widths = [rest - pib, rank, signature, pib, date]
            height = _table_height(texts, widths, size)
            if best is None or height < best[1] - 1e-9:
                best = (widths, height)
    if best is None:  # слова ширші за сторінку - колонки пропорційно (Word перенесе по літерах)
        widths = [total * share / sum(_FALLBACK_SHARES) for share in _FALLBACK_SHARES]
        best = (widths, _table_height(texts, widths, size))
    return best


@lru_cache(maxsize=256)
def _table_widths(table, size, total):
    """_column_widths за самими текстами таблиці (рядки - кортежі): у більшості БР
    місяця люди й посади ті самі, тож підбирати ширини вдруге не треба."""
    return _column_widths([[Text(cell) for cell in row] for row in table], size, total)


def _paragraphs_height(lines, width):
    return sum(Text(line).lines(width, _TEXT_SIZE) for line in lines) * line_height_cm(_TEXT_SIZE)


def _table_layout(doc, captions, headers, rows, lantern_lines):
    """(кегль, ширини колонок) таблиці: найбільший кегль, з яким заголовок,
    таблиця, порожній рядок і ліхтарик уміщуються на одну сторінку doc."""
    section = doc.sections[-1]
    width = (section.page_width - section.left_margin - section.right_margin) / 360000 - 0.01
    height = (section.page_height - section.top_margin - section.bottom_margin) / 360000
    budget = height - _SAFETY_CM - _paragraphs_height([*captions, "", *lantern_lines], width)
    table = tuple(tuple(row) for row in [headers, *rows])
    layout = None
    for size in _TABLE_SIZES:
        widths, table_height = _table_widths(table, size, width)
        layout = (size, widths)
        if table_height <= budget:
            return layout
    if not _RUN["overflow_warned"]:
        _RUN["overflow_warned"] = True
        print_yellow(f"Аркуш доведення: {len(rows)} рядків таблиці не вміщуються на одну сторінку навіть кеглем "
                     f"{_TABLE_SIZES[-1]} - зменште кількість порожніх рядків (НАЛАШТУВАННЯ.xlsx, аркуш «Доведення»).")
    return layout


# ---------------------------------------------------------------- аркуш


def add_acquaintance_sheet(doc, date_text, number=None, higher_commanders=None, subdivisions=None,
                           texts=None, lantern=None, people=None, officials=None):
    """Аркуш доведення з нової сторінки в кінці документа doc. higher_commanders
    і subdivisions - шапка цього БР (None - як у щоденного БР: усі адресати);
    date_text і number - дата й номер БР для написів {date} і {number}.
    officials - хто на посадах (content/officials.Officials); None - з
    officials_for_run (content/officials.current_officials), а з people - за рядками таблиці "Хто
    ознайомлюється", без ОБЛІК.xlsx)."""
    texts = ACQUAINTANCE_TEXTS if texts is None else texts
    lantern = LANTERN_TEXTS if lantern is None else lantern
    if officials is None:
        officials = Officials(people) if people is not None else current_officials()
    recipients = [*(SEQUENCE_HIGHER_COMMANDER if higher_commanders is None else higher_commanders),
                  *(SEQUENCE if subdivisions is None else subdivisions)]
    values = {
        "unit": f"{SHORT_UNIT_BATTALION} {SHORT_UNIT_BRIGADE}", "battalion": SHORT_UNIT_BATTALION,
        "brigade": SHORT_UNIT_BRIGADE, "date": date_text, "number": number or "___",
    }
    try:
        day = to_date(date_text)
    except ValueError:
        day = None

    captions = [line for line in (_fill(texts.get(key), values) for key in ("AQ_TITLE", "AQ_SUBTITLE")) if line]
    headers = [_fill(texts.get(key), values) for key in (
        "AQ_HEADER_POSITION", "AQ_HEADER_RANK", "AQ_HEADER_SIGNATURE", "AQ_HEADER_PIB", "AQ_HEADER_DATE")]
    rows = [[person.get("position") or person.get("short") or "", person.get("rank") or "", "", person.get("pib") or "", date_text]
            for person in acquaintance_people(recipients, officials, day)]
    rows += [["", "", "", "", ""] for _ in range(_empty_rows(texts))]
    lantern_lines = [line for line in (_fill(lantern.get(key), values) for key in _LANTERN_KEYS) if line]
    size, widths = _table_layout(doc, captions, headers, rows, lantern_lines)

    # Аркуш - з нової сторінки: розрив перед першим його абзацом.
    for line in captions or [""]:
        add_paragraph_with_style(doc, line, font_size=_TEXT_SIZE, alignment=WD_ALIGN_PARAGRAPH.CENTER)
    doc.paragraphs[-len(captions or [""])].paragraph_format.page_break_before = True
    create_table(doc, headers, rows, widths_cm=widths, font_size=size, header_bold=False,
                 body_first_line_bold=False, body_italic_first_cell=False)
    table = doc.tables[-1]
    for row in table.rows:
        for cell in row.cells:
            for paragraph in cell.paragraphs:
                _set_paragraph_mark_font(paragraph, _FONT, size)  # порожні рядки - того самого кегля
                for run in paragraph.runs:  # і порожній фрагмент, що лишає cell.text = "" (інакше Calibri 11)
                    if run._r.rPr is None:  # решту вже оформив create_table - так само
                        run.font.name, run.font.size = _FONT, Pt(size)
    for cell in table.rows[0].cells:
        _center(cell)
    # Якщо таблиця все ж не вмістилась - рядок заголовків повторюється на наступній сторінці.
    table.rows[0]._tr.get_or_add_trPr().append(OxmlElement("w:tblHeader"))
    for row in table.rows[1:]:
        _center(row.cells[_RANK])

    add_paragraph_with_style(doc, "", font_size=_TEXT_SIZE)
    for line in lantern_lines:
        add_paragraph_with_style(doc, line, font_size=_TEXT_SIZE, alignment=WD_ALIGN_PARAGRAPH.LEFT)
