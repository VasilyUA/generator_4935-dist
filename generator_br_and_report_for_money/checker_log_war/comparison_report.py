"""Звіт Word про різницю між витягами з ЖБД і самими ЖБД - для звичайного
користувача: зведення по днях, а далі по кожному файлу ЖБД таблиця, що в ньому на
що замінити (рядки таблиць - comparison_rows.py)."""
import os
from datetime import datetime, timedelta

from docx import Document
from docx.enum.section import WD_ORIENT, WD_SECTION
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

from checker_log_war.comparison_rows import advice, count_text, different_count, extract_rows, plural
from checker_log_war.extract_comparison import ABSENT, EXTRA, POINTS, SAME

FONT = "Times New Roman"
RED, GREEN, GREY = RGBColor(0xA6, 0x00, 0x00), RGBColor(0x00, 0x61, 0x2A), RGBColor(0x59, 0x59, 0x59)
# Тло слів, що відрізняються, і клітинок зведення.
RED_FILL, GREEN_FILL, AMBER_FILL = "FBDCD8", "D5EFDB", "FFF0C9"
HEAD_FILL = "D9E2F3"

_SUMMARY_WIDTHS = (Cm(4.2), Cm(4.8), Cm(5.9), Cm(5.9), Cm(5.9))
_DAY_WIDTHS = (Cm(4.3), Cm(11.2), Cm(11.2))
_TEXT_SIZE = 11
# Довший рядок таблиці може переходити на наступну сторінку, а коротша таблиця
# стоїть на одній сторінці.
_KEEP_ROW_CHARS, _KEEP_TABLE_ROWS = 2400, 14


def dates_text(dates):
    """"01.11-05.11, 07.11, 09.11-30.11" - дні поспіль одним проміжком."""
    dates = sorted(set(dates))
    parts, start, previous = [], None, None
    for date in dates:
        if start is None:
            start = previous = date
        elif date - previous == timedelta(days=1):
            previous = date
        else:
            parts.append((start, previous))
            start = previous = date
    if start is not None:
        parts.append((start, previous))
    return ", ".join(first.strftime("%d.%m") if first == last else f"{first.strftime('%d.%m')}-{last.strftime('%d.%m')}"
                     for first, last in parts)


# ---------------------------------------------------------------------- документ

def _set_page(doc):
    style = doc.styles["Normal"]
    style.font.name, style.font.size = FONT, Pt(12)
    style.element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
    style.paragraph_format.space_after = Pt(4)
    for name, size, before in (("Heading 1", 15, 14), ("Heading 2", 13, 12)):   # заголовки - для панелі навігації Word
        heading = doc.styles[name]
        heading.font.name, heading.font.size, heading.font.bold = FONT, Pt(size), True
        heading.font.color.rgb = RGBColor(0, 0, 0)
        for attribute in ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme"):
            heading.element.rPr.rFonts.attrib.pop(qn(attribute), None)
        heading.paragraph_format.space_before, heading.paragraph_format.space_after = Pt(before), Pt(4)
        heading.paragraph_format.keep_with_next = True
    section = doc.sections[0]
    section.orientation = WD_ORIENT.LANDSCAPE
    section.page_width, section.page_height = Cm(29.7), Cm(21)
    section.left_margin = section.right_margin = Cm(1.5)
    section.top_margin = section.bottom_margin = Cm(1.4)


def _fill(properties, color):
    shading = OxmlElement("w:shd")
    shading.set(qn("w:val"), "clear")
    shading.set(qn("w:color"), "auto")
    shading.set(qn("w:fill"), color)
    properties.append(shading)


def _run(paragraph, text, size=None, bold=False, color=None, look=""):
    run = paragraph.add_run(text)
    if size:
        run.font.size = Pt(size)
    if look in ("old", "new"):
        run.font.color.rgb, run.bold = (RED, None) if look == "old" else (GREEN, True)
        _fill(run._r.get_or_add_rPr(), RED_FILL if look == "old" else GREEN_FILL)
    elif look == "note":
        run.italic, run.font.color.rgb = True, GREY
    if bold:
        run.bold = True
    if color is not None:
        run.font.color.rgb = color
    return run


def _write_lines(cell, lines, size=_TEXT_SIZE):
    """lines - [[(шматок, вигляд)]] - по абзацу клітинки на елемент."""
    for index, line in enumerate(lines):
        paragraph = cell.paragraphs[0] if index == 0 else cell.add_paragraph()
        paragraph.paragraph_format.space_after = Pt(1)
        for text, look in line:
            _run(paragraph, text, size=size, bold=look == "bold", look=look)


def _table(doc, titles, widths, rows_count):
    """Таблиця з рядком заголовків, що повторюється на кожній сторінці. -> [[клітинки рядка]]."""
    table = doc.add_table(rows=rows_count + 1, cols=len(titles))
    table.style = "Table Grid"
    table.autofit = False
    rows = list(table.rows)
    cells = [row.cells for row in rows]
    for column, width in zip(table.columns, widths):
        column.width = width
    for row in cells:
        for cell, width in zip(row, widths):
            cell.width = width
    repeated = OxmlElement("w:tblHeader")
    rows[0]._tr.get_or_add_trPr().append(repeated)
    for cell, title in zip(cells[0], titles):
        _run(cell.paragraphs[0], title, size=_TEXT_SIZE, bold=True)
        cell.paragraphs[0].paragraph_format.space_after = Pt(1)
        cell.paragraphs[0].paragraph_format.keep_with_next = True
        _fill(cell._tc.get_or_add_tcPr(), HEAD_FILL)
    return rows[1:], cells[1:]


def _keep_row_together(row):
    row._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))


def _bookmark(paragraph, name, number):
    for tag in ("w:bookmarkStart", "w:bookmarkEnd"):
        mark = OxmlElement(tag)
        mark.set(qn("w:id"), str(number))
        if tag == "w:bookmarkStart":
            mark.set(qn("w:name"), name)
        paragraph._p.append(mark)


def _link(paragraph, text, bookmark):
    """Текст-посилання на місце в цьому ж документі (Ctrl+клік)."""
    link = OxmlElement("w:hyperlink")
    link.set(qn("w:anchor"), bookmark)
    run = _run(paragraph, text, size=_TEXT_SIZE, color=RGBColor(0x1F, 0x4E, 0x9E))
    run.underline = True
    link.append(run._r)
    paragraph._p.append(link)


def _bookmark_name(day):
    return f"day_{day.date:%d_%m_%Y}"


def _period(days):
    """"05.11.2026" або "05.11-07.11.2026"."""
    first, last = days[0].date, days[-1].date
    return f"{last:%d.%m.%Y}" if first == last else f"{first:%d.%m}-{last:%d.%m.%Y}"


# --------------------------------------------------------------------- зведення

def _state_text(result):
    """(текст клітинки зведення, тло) для одного пункту витягу; None - пункту у витязі немає."""
    if result is None:
        return "у витязі немає", None
    if result.state == ABSENT:
        return "тексту немає", RED_FILL
    different, extra = different_count(result), sum(1 for finding in result.findings if finding.kind == EXTRA)
    parts = []
    if different and different == result.paragraphs:
        parts.append("відрізняється весь текст" if different > 1 else "відрізняється")
    elif different:
        parts.append(f"{plural(different, 'відрізняється', 'відрізняються', 'відрізняються')} {different} з "
                     f"{count_text(result.paragraphs, 'абзацу', 'абзаців', 'абзаців')}")
    if extra:
        parts.append(count_text(extra, "зайвий абзац", "зайві абзаци", "зайвих абзаців").replace(" ", "\u00a0"))
    if parts:
        return ", ".join(parts), AMBER_FILL
    return ("збігається" if result.state == SAME else "лише дрібне"), GREEN_FILL


def _all_absent(day):
    return all(result.state == ABSENT for result in day.points)


def _next_day(day, following):
    return following.date - day.date == timedelta(days=1)


def _summary_rows(days):
    """[(дні, витяг або None - усі, {пункт: PointResult})]; дні поспіль, за які в ЖБД
    немає тексту жодного пункту, - одним рядком."""
    rows = []
    for day in days:
        if not _all_absent(day):
            rows += [([day], extract, {result.point: result for result in day.points if result.extract is extract})
                     for extract in day.extracts]
        elif rows and rows[-1][1] is None and _next_day(rows[-1][0][-1], day):
            rows[-1][0].append(day)
        else:
            rows.append(([day], None, {result.point: result for result in day.points}))
    return rows


def _write_summary(doc, days):
    summary = _summary_rows(days)
    rows, cells = _table(doc, ("ЖБД", "Витяг", *(f"Пункт {point}" for point in POINTS)), _SUMMARY_WIDTHS, len(summary))
    for row, row_cells, (row_days, extract, results) in zip(rows, cells, summary):
        _keep_row_together(row)
        if len(row_days) == 1 and row_days[0].findings:
            _link(row_cells[0].paragraphs[0], _period(row_days), _bookmark_name(row_days[0]))
            row_cells[0].paragraphs[0].paragraph_format.space_after = Pt(1)
        else:
            _write_lines(row_cells[0], [[(_period(row_days), "")]])
        label = extract.label if extract else ", ".join(item.label for item in row_days[0].extracts)
        _write_lines(row_cells[1], [[(label if len(row_days) == 1 else "усі витяги цих днів", "")]])
        for cell, point in zip(row_cells[2:], POINTS):
            text, fill = _state_text(results.get(point))
            _write_lines(cell, [[(text, "" if fill else "note")]])
            if fill:
                _fill(cell._tc.get_or_add_tcPr(), fill)


def _write_legend(doc, days):
    """Що означають позначки зведення - лише ті, які в ньому є."""
    results = [result for day in days for result in day.points]
    legend = []
    if any(result.state == ABSENT for result in results):
        legend.append(("тексту немає", RED_FILL, "цього пункту витягу в ЖБД немає зовсім: відкрийте витяг за той самий день і "
                                                 "скопіюйте з нього весь текст пункту."))
    if any(finding.kind == EXTRA or not finding.small for result in results for finding in result.findings):
        legend.append(("відрізняється", AMBER_FILL, "що саме замінити, написано далі під цією датою (Ctrl + клік по даті - перехід до неї)."))
    if any(finding.small for result in results for finding in result.findings):
        legend.append(("лише дрібне", GREEN_FILL, "слова ті самі, різняться тільки великі літери чи розділові знаки."))
    for index, (label, fill, text) in enumerate(legend):
        paragraph = doc.add_paragraph()
        paragraph.paragraph_format.space_before = Pt(0 if index else 6)
        paragraph.paragraph_format.space_after = Pt(2)
        _fill(_run(paragraph, label, size=11)._r.get_or_add_rPr(), fill)
        _run(paragraph, f" - {text}", size=11)


# ------------------------------------------------------------------------- дні

def _field(paragraph, code):
    """Поле, яке рахує сам Word (номер сторінки)."""
    simple_field = OxmlElement("w:fldSimple")
    simple_field.set(qn("w:instr"), code)
    simple_field.append(_run(paragraph, "")._r)
    paragraph._p.append(simple_field)


def _start_days(doc, folder_name):
    """Нова сторінка; далі вгорі кожної - який це звіт і номер сторінки."""
    section = doc.add_section(WD_SECTION.NEW_PAGE)
    section.header_distance = Cm(0.7)
    section.header.is_linked_to_previous = False
    doc.styles["Header"].font.size, doc.styles["Header"].font.color.rgb = Pt(10), GREY
    paragraph = section.header.paragraphs[0]
    paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    _run(paragraph, f"Різниця з ЖБД, {folder_name}   |   сторінка ")
    _field(paragraph, "PAGE")
    doc.add_paragraph("Що замінити в кожному ЖБД", style="Heading 1").paragraph_format.space_before = Pt(0)


def _day_tables(day):
    """[(витяг, порада, рядки таблиці)] витягів дня, у яких є відмінності."""
    tables = []
    for extract in day.extracts:
        results = [result for result in day.points if result.extract is extract]
        if any(result.findings for result in results):
            tables.append((extract, advice(results), extract_rows(results)))
    return tables


def _same_tables(days):
    """[(дні, таблиці)]: дні поспіль з однаковими замінами - разом."""
    groups = []
    for day in days:
        tables = _day_tables(day)
        content = [(hint, [row.content() for row in rows]) for _extract, hint, rows in tables]
        if groups and groups[-1][2] == content and _next_day(groups[-1][0][-1], day):
            groups[-1][0].append(day)
            groups[-1][1].append(tables)
        else:
            groups.append(([day], [tables], content))
    return [(group_days, tables) for group_days, tables, _content in groups]


def _write_row(row, cells, content, keep_with_next):
    if sum(len(text) for line in content.left + content.right for text, _look in line) <= _KEEP_ROW_CHARS:
        _keep_row_together(row)
    place = [[(points, "bold")] + ([(f": {names}", "")] if names else []) for points, names in content.place_lines()]
    _write_lines(cells[0], place + [[(note, "note")] for note in content.notes()])
    _write_lines(cells[1], content.left)
    _write_lines(cells[2], content.right)
    if keep_with_next:
        for cell in cells:
            for paragraph in cell.paragraphs:
                paragraph.paragraph_format.keep_with_next = True


def _write_days(doc, days, tables, first_bookmark):
    """Розділ одного дня або кількох днів, у яких усі заміни однакові."""
    title = os.path.splitext(os.path.basename(days[0].jbd_path))[0] if len(days) == 1 else f"ЖБД {_period(days)}"
    heading = doc.add_paragraph(title, style="Heading 2")
    for number, day in enumerate(days, first_bookmark):
        _bookmark(heading, _bookmark_name(day), number)
    if len(days) > 1:
        _run(heading, f" - у {len(days)} файлах замінити те саме")
    # День - і в шапці таблиці: вона повторюється вгорі кожної сторінки, на яку перейшла таблиця.
    titles = (f"Де в ЖБД {dates_text([day.date for day in days])}", "Зараз у ЖБД", "Має бути, як у витязі")
    for index, (_extract, hint, rows) in enumerate(tables[0]):
        extracts = [day_tables[index][0].label for day_tables in tables]
        paragraph = doc.add_paragraph()
        paragraph.paragraph_format.keep_with_next = True
        _run(paragraph, f"{plural(len(extracts), 'Витяг', 'Витяги', 'Витяги')} {', '.join(extracts)}. ")
        if hint:
            _run(paragraph, hint, bold=True)
        table_rows, cells = _table(doc, titles, _DAY_WIDTHS, len(rows))
        for number, (row, row_cells, content) in enumerate(zip(table_rows, cells, rows), 1):
            _write_row(row, row_cells, content, len(rows) <= _KEEP_TABLE_ROWS and number < len(rows))
        doc.add_paragraph().paragraph_format.space_after = Pt(0)


def write_report(comparison, path, checked_at=None):
    """Пише звіт у path (.docx). Повертає path."""
    checked_at = checked_at or datetime.now()
    folder_name = os.path.basename(os.path.normpath(comparison.log_war_dir))
    days = [day for day in comparison.days if not day.error]

    doc = Document()
    _set_page(doc)
    for text, size, bold, color in (
            ("Різниця між ЖБД і витягами з ЖБД", 17, True, None),
            (f"{folder_name}, перевірено {checked_at:%d.%m.%Y о %H:%M}", 11, False, GREY)):
        paragraph = doc.add_paragraph()
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _run(paragraph, text, size=size, bold=bold, color=color)

    if any(day.findings for day in days):
        paragraph = doc.add_paragraph()
        _run(paragraph, "Як читати. ", bold=True)
        _run(paragraph, "У таблицях ліворуч - як написано в ЖБД зараз, праворуч - як у витязі. Замініть у ЖБД ")
        _run(paragraph, "червоне", look="old")
        _run(paragraph, " на ")
        _run(paragraph, "зелене", look="new")
        _run(paragraph, "; де стоїть \"...\", текст однаковий. Якщо ж правильно написано в ЖБД, а помилка у витязі, цей рядок пропустіть.")
    _run(doc.add_paragraph(), "Порівняно лише пункти 4, 5 і 6: решти тексту ЖБД у витягах немає.")

    if days:
        doc.add_paragraph("По днях", style="Heading 1")
        _write_summary(doc, days)
        _write_legend(doc, days)
        if all(day.same for day in days):
            _run(doc.add_paragraph(), "Розбіжностей немає.", bold=True)
    if comparison.without_log_war:
        _run(doc.add_paragraph(), f"Немає файлів ЖБД за {dates_text([date for date, _extracts in comparison.without_log_war])} - "
                                  "витяги за ці дні не порівняно.")
    for day in comparison.days:
        if day.error:
            _run(doc.add_paragraph(), f"Не вдалось прочитати {os.path.basename(day.jbd_path)}: {day.error}.", color=RED)

    detailed = _same_tables([day for day in days if day.findings])
    if detailed:
        _start_days(doc, folder_name)
        bookmark = 1
        for group_days, tables in detailed:
            _write_days(doc, group_days, tables, bookmark)
            bookmark += len(group_days)

    doc.save(path)
    return path


def report_path(extracts_dir, log_war_dir):
    """"Різниця з ЖБД (Листопад МП 2026).docx" у теці витягів; якщо файл
    відкритий у Word - "... (2).docx" тощо."""
    folder_name = os.path.basename(os.path.normpath(log_war_dir)) or "ЖБД"
    base = os.path.join(extracts_dir, f"Різниця з ЖБД ({folder_name})")
    candidate, number = f"{base}.docx", 2
    while os.path.exists(candidate) and not _writable(candidate):
        candidate = f"{base} ({number}).docx"
        number += 1
    return candidate


def _writable(path):
    try:
        with open(path, "a+b"):
            return True
    except OSError:
        return False
