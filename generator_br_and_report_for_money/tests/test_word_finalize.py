import sys
from pathlib import Path

sys.path.append(str(Path(__file__).resolve().parent.parent))

import pytest
from docx import Document

from generators import word_finalize
from utils import word_app
from generators.word_finalize import (
    FinalizeError,
    REPORT_SHEETS_BLANK,
    REPORT_SHEETS_MARKER,
    finalize_report_sheet_count,
    finalize_report_with_word,
    finalize_report_without_word,
)


class _FakeFind:
    def __init__(self):
        self.executed = []

    def ClearFormatting(self):
        pass

    @property
    def Replacement(self):
        return self

    def Execute(self, *args):
        self.executed.append(args)


class _FakeDoc:
    def __init__(self, pages, fail=False):
        self.pages = pages
        self.fail = fail
        self.find = _FakeFind()
        self.saved = self.closed = False

    def Repaginate(self):
        if self.fail:
            raise RuntimeError("COM error")

    def ComputeStatistics(self, kind):
        assert kind == word_finalize.WD_STATISTIC_PAGES
        return self.pages

    @property
    def Content(self):
        return self

    @property
    def Find(self):
        return self.find

    def Save(self):
        self.saved = True

    def Close(self, save):
        self.closed = True


class _FakeWord:
    def __init__(self, doc):
        self.doc = doc
        self.opened = []
        self.quit = False
        self.Name = "Microsoft Word"

    @property
    def Documents(self):
        return self

    def Open(self, path, AddToRecentFiles):
        self.opened.append(path)
        return self.doc

    def Quit(self, save=None):
        self.quit = True


def _use_word(monkeypatch, word):
    started = []
    monkeypatch.setattr(word_app, "_start_word", lambda: started.append(word) or word)
    return started


def test_finalize_report_with_word_computes_pages_and_replaces_marker(tmp_path, monkeypatch):
    doc = _FakeDoc(133)
    word = _FakeWord(doc)
    _use_word(monkeypatch, word)
    assert finalize_report_with_word(tmp_path / "b.docx") == 133
    replace = doc.find.executed[0]
    assert replace[0] == REPORT_SHEETS_MARKER
    assert replace[9] == "133 (ста тридцяти трьох)"
    assert replace[10] == word_finalize.WD_REPLACE_ALL
    assert doc.saved and doc.closed and word.quit


def test_finalize_report_with_word_wraps_com_errors(tmp_path, monkeypatch):
    word = _FakeWord(_FakeDoc(1, fail=True))
    _use_word(monkeypatch, word)
    with pytest.raises(FinalizeError, match="COM error"):
        finalize_report_with_word(tmp_path / "b.docx")
    assert word.doc.closed and word.quit


def test_finalize_report_with_word_reports_missing_word(tmp_path, monkeypatch):
    def _no_word():
        raise ImportError("no pywin32")
    monkeypatch.setattr(word_app, "_start_word", _no_word)
    with pytest.raises(FinalizeError, match="недоступний"):
        finalize_report_with_word(tmp_path / "b.docx")


def test_finalize_report_with_word_ignores_errors_while_closing(tmp_path, monkeypatch):
    word = _FakeWord(_FakeDoc(3))

    def _quit(save=None):
        raise RuntimeError("already closed")
    word.Quit = _quit
    _use_word(monkeypatch, word)
    assert finalize_report_with_word(tmp_path / "b.docx") == 3


def test_reports_of_one_run_share_one_word(tmp_path, monkeypatch):
    """Запуск і закриття Word - кілька секунд, тож головний рапорт і рапорт
    командира (index.py) рахує один Word; закривається він після обох."""
    word = _FakeWord(_FakeDoc(3))
    started = _use_word(monkeypatch, word)
    with word_app.shared_word():
        finalize_report_with_word(tmp_path / "a.docx")
        finalize_report_with_word(tmp_path / "b.docx")
        assert len(started) == 1 and not word.quit
    assert word.quit


@pytest.mark.parametrize("left_open", [1, 0])
def test_word_with_a_document_left_open_is_shown_not_closed(monkeypatch, left_open):
    """Документ, який користувач відкрив подвійним кліком, міг потрапити в
    прихований Word: закрити його - втратити правки, лишити прихованим - файл
    зайнятий, а вікна немає."""
    class Word:
        Name, Visible, DisplayAlerts, quit = "Word", False, 0, False
        Documents = type("Documents", (), {"Count": left_open})()

        def Quit(self, save=None):
            self.quit = True

    word = Word()
    _use_word(monkeypatch, word)
    with word_app.shared_word() as get_word:
        assert get_word() is word
    assert (word.Visible, word.quit) == ((True, False) if left_open else (False, True))


def test_finalize_report_without_word_replaces_marker_with_blank(tmp_path):
    path = tmp_path / "b.docx"
    doc = Document()
    doc.add_paragraph(f"Рапорт подається на {REPORT_SHEETS_MARKER} аркушах.")
    doc.add_paragraph("інший текст")
    doc.save(path)

    finalize_report_without_word(path)

    result = Document(path)
    assert result.paragraphs[0].text == f"Рапорт подається на {REPORT_SHEETS_BLANK} аркушах."
    assert result.paragraphs[1].text == "інший текст"


def test_finalize_report_sheet_count_uses_word_result_when_available(tmp_path, monkeypatch):
    calls = []
    monkeypatch.setattr(word_finalize, "finalize_report_with_word", lambda path, **_kwargs: calls.append(path) or 42)
    monkeypatch.setattr(word_finalize, "finalize_report_without_word", lambda path: calls.append(("fallback", path)))

    finalize_report_sheet_count("report.docx")

    assert calls == ["report.docx"]


def test_finalize_report_sheet_count_falls_back_without_crashing_when_word_fails(tmp_path, monkeypatch, capsys):
    """РЕГРЕСІЯ: відсутність/збій Word НЕ має валити всю генерацію рапорту -
    лишається прочерк, лише жовте попередження в термінал."""
    monkeypatch.setattr(word_finalize, "finalize_report_with_word",
                        lambda path, **_kwargs: (_ for _ in ()).throw(FinalizeError("Word недоступний")))
    fallback_calls = []
    monkeypatch.setattr(word_finalize, "finalize_report_without_word", lambda path: fallback_calls.append(path))

    finalize_report_sheet_count("report.docx")

    assert fallback_calls == ["report.docx"]
    assert "Word недоступний" in capsys.readouterr().out


class _FakeRange:
    def __init__(self, end_page):
        self.end_page = end_page

    def Information(self, kind):
        assert kind == word_finalize.WD_ACTIVE_END_PAGE_NUMBER
        return self.end_page


class _FakeSections:
    def __init__(self, end_pages):
        self.end_pages = end_pages

    @property
    def Count(self):
        return len(self.end_pages)

    def __call__(self, index):
        return type("Section", (), {"Range": _FakeRange(self.end_pages[index - 1])})()


def test_finalize_report_with_word_does_not_count_the_approvals_page(tmp_path, monkeypatch):
    """Сторінка погодження - остання секція, зворот останнього аркуша: у
    "Рапорт подається на ... аркушах" - сторінки до неї (кінець передостанньої секції)."""
    word = _FakeWord(_FakeDoc(134))
    word.Documents.doc.Sections = _FakeSections([133, 134])

    _use_word(monkeypatch, word)
    pages = finalize_report_with_word(tmp_path / "b.docx", exclude_last_section=True)

    assert pages == 133


class _FakeProgress:
    def __init__(self):
        self.amounts = []

    def advance(self, amount):
        self.amounts.append(amount)


def test_finalize_report_sheet_count_reports_each_word_step_to_progress(monkeypatch):
    progress = _FakeProgress()

    def fake_word(path, steps, exclude_last_section):
        for step in ("open_word", "open_document", "repaginate", "count", "save"):
            steps.advance(step)
        return 3

    monkeypatch.setattr(word_finalize, "finalize_report_with_word", fake_word)

    finalize_report_sheet_count("report.docx", progress=progress)

    assert len([amount for amount in progress.amounts if amount]) == 5
    assert sum(progress.amounts) == pytest.approx(word_finalize.FINALIZE_WEIGHT)


def test_finalize_report_sheet_count_fills_the_progress_even_when_word_fails(monkeypatch):
    progress = _FakeProgress()

    def failing_word(path, steps, exclude_last_section):
        steps.advance("open_word")
        raise FinalizeError("Word впав")

    monkeypatch.setattr(word_finalize, "finalize_report_with_word", failing_word)
    monkeypatch.setattr(word_finalize, "finalize_report_without_word", lambda path: None)

    finalize_report_sheet_count("report.docx", progress=progress)

    assert sum(progress.amounts) == pytest.approx(word_finalize.FINALIZE_WEIGHT)
