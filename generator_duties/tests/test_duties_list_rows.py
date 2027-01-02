"""Рядок листа ознайомлення не розривається між сторінками: не вміщується внизу - цілком переходить на наступну.

Де закінчиться сторінка, знає лише Word, тому головна перевірка - справжнім Word: він друкує книгу в PDF, а тест
шукає, на якій сторінці початок і кінець кожного рядка. Word - окремий прихований екземпляр, як під час генерації;
на комп'ютері без нього ці тести пропускаються. Заборона розриву в самому файлі перевіряється і без Word."""
import re
from collections import Counter

import pytest
from docx import Document
from docx.enum.table import WD_ROW_HEIGHT_RULE
from docx.oxml.ns import qn

from constants import BOOKS, SHEET_FUNCTIONAL
from content.duties_table import DutiesTable, SheetDuties
from content.positions import group_positions
from content.roster_reader import Slot
from generators.book_builder import LIST_COLUMNS, BookInput, Signer, build_book
from generators.word_finalize import _open_word

WD_EXPORT_FORMAT_PDF = 17
STAFF_ROWS, BLANK_ROWS = 45, 15
# (звання, ПІБ, ВОС): слова, які ледь уміщаються у вузькі колонки.
PEOPLE = (
    ("молодший лейтенант", "ДВАНАДЦЯТИЙ Дванадцятий Дванадцятий", "100000М"),
    ("", "", "1000001"),
    ("старший сержант", "П'ЯТНАДЦЯТИЙ П'ятнадцятий П'ятнадцятий", "100000М/000"),
    ("головний старшина", "ПЕРШИЙ Перший Перший", "100000М"),
)


def _slots():
    return [Slot(row, "Стрілець", *PEOPLE[row % len(PEOPLE)]) for row in range(1, STAFF_ROWS + 1)]


def _save_book(path):
    positions = group_positions(_slots())
    for position in positions:
        for slot in position.slots:
            # Від 1 до 7 рядків тексту: кінець сторінки припадає на різні місця рядка таблиці.
            filler = "взводу матеріального забезпечення " * (slot.row % 4)
            slot.display = f"Початок{slot.row} {filler}кінець{slot.row}"
    doc, _ = build_book(BookInput(BOOKS[0], 2027, {}, Signer(), positions, SheetDuties(DutiesTable(), SHEET_FUNCTIONAL),
                                  blank_rows=BLANK_ROWS))
    doc.save(path)


def test_splitting_is_forbidden_for_every_row_of_saved_file(tmp_path):
    _save_book(tmp_path / "книга.docx")
    rows = list(Document(tmp_path / "книга.docx").tables[-1].rows)
    assert len(rows) == 1 + STAFF_ROWS + BLANK_ROWS
    flags = [row._tr.trPr.find(qn("w:cantSplit")) for row in rows]
    assert all(flag is not None and flag.get(qn("w:val")) == "true" for flag in flags)
    # Висота «не менше»: довгий текст розсуває рядок, а не обрізається.
    assert {row.height_rule for row in rows[1:]} == {WD_ROW_HEIGHT_RULE.AT_LEAST}


@pytest.fixture(scope="module")
def printed(tmp_path_factory):
    """Сторінки листа, надруковані Word: (як у книзі; для контролю - з дозволеним розривом рядків)."""
    pytest.importorskip("win32com.client")
    pdfium = pytest.importorskip("pypdfium2")
    folder = tmp_path_factory.mktemp("list")
    _save_book(folder / "книга.docx")
    try:
        word, release = _open_word()
    except Exception as e:
        pytest.skip(f"Word недоступний ({e})")
    try:
        doc = word.Documents.Open(str(folder / "книга.docx"), ReadOnly=True, AddToRecentFiles=False)
        doc.ExportAsFixedFormat(str(folder / "книга.pdf"), WD_EXPORT_FORMAT_PDF)
        doc.Tables(doc.Tables.Count).Rows.AllowBreakAcrossPages = True
        doc.ExportAsFixedFormat(str(folder / "контроль.pdf"), WD_EXPORT_FORMAT_PDF)
        doc.Close(False)
    finally:
        word.Quit()
        release()

    def pages(name):
        with pdfium.PdfDocument(folder / name) as pdf:
            texts = [page.get_textpage().get_text_range() for page in pdf]
        return [text for text in texts if LIST_COLUMNS[-1] in text]  # рядок назв колонок - на кожній сторінці листа

    return pages("книга.pdf"), pages("контроль.pdf")


def _split_rows(pages):
    """Рядки, початок і кінець яких - на різних сторінках."""
    found = {"Початок": {}, "кінець": {}}
    for number, text in enumerate(pages):
        for mark, row in re.findall(r"(Початок|кінець)(\d+)", text):
            found[mark][int(row)] = number
    assert sorted(found["Початок"]) == sorted(found["кінець"]) == list(range(1, STAFF_ROWS + 1))
    return [row for row, page in found["Початок"].items() if found["кінець"][row] != page]


def test_no_row_is_split_between_printed_pages(printed):
    pages, _ = printed
    assert len(pages) >= 4
    assert _split_rows(pages) == []


def test_same_rows_are_split_when_it_is_allowed(printed):
    """Контроль: з дозволеним розривом Word розриває ці самі рядки - отже, тест вище справді бачить розрив."""
    _, pages = printed
    assert len(_split_rows(pages)) >= 2


def test_ranks_names_and_codes_are_not_broken_inside_word(printed):
    """Слово, ширше за колонку, Word ламає посередині («лейтена / нт»)."""
    pages, _ = printed
    expected = Counter(word for slot in _slots() for text in (slot.rank, slot.pib, slot.vos)
                       for word in re.findall(r"[^ /]+/?", text))
    text = "\n".join(pages)
    assert {word: len(re.findall(rf"(?<!\S){re.escape(word)}(?!\S)", text)) for word in expected} == expected
