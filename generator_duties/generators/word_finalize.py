"""Доведення книги через Word (COM, pywin32): оновити поля (номери сторінок у
ЗМІСТі) й порахувати сторінки - python-docx цього не вміє, лише Word.

Без Word (немає pywin32/Word, помилка COM) - finalize_without_word: Word
запропонує оновити ЗМІСТ під час відкриття (Ctrl+A, F9 - вручну)."""
import os

from docx import Document

from utils.docx_utils import enable_update_fields_on_open

WD_STATISTIC_PAGES = 2


class FinalizeError(Exception):
    pass


def sheets_for_pages(pages, duplex):
    """Аркуші: одна сторінка на аркуш, або дві при друці з двох боків."""
    return (pages + 1) // 2 if duplex else pages


def _open_word():
    import pythoncom
    import win32com.client
    pythoncom.CoInitialize()
    # Окремий екземпляр Word - не чіпає документів, відкритих користувачем.
    word = win32com.client.DispatchEx("Word.Application")
    word.Visible = False
    word.DisplayAlerts = 0
    return word, pythoncom.CoUninitialize


# Кроки, про які finalize_with_word повідомляє on_step (перед кожним) - для
# індикатора поступу: найдовше Word рахує сторінки (~10 с на книгу в 500 сторінок).
STEP_OPEN = "open"
STEP_PAGINATE = "paginate"
STEP_COUNT = "count"
STEP_SAVE = "save"


def finalize_with_word(path, duplex=False, on_step=None, open_word=None):
    """→ (сторінок, аркушів). FinalizeError, якщо Word недоступний чи впав.
    on_step(крок) - перед кожним кроком (STEP_*)."""
    step = on_step or (lambda name: None)
    step(STEP_OPEN)
    try:
        word, release = (open_word or _open_word)()
    except Exception as e:
        raise FinalizeError(f"Word недоступний ({e})") from e
    doc = None
    try:
        doc = word.Documents.Open(os.path.abspath(path), AddToRecentFiles=False)
        step(STEP_PAGINATE)
        doc.Repaginate()
        step(STEP_COUNT)
        doc.Fields.Update()
        pages = doc.ComputeStatistics(WD_STATISTIC_PAGES)
        step(STEP_SAVE)
        # Удруге: вписані номери могли перенести рядки ЗМІСТу й зсунути сторінки.
        doc.Fields.Update()
        doc.Save()
        return pages, sheets_for_pages(pages, duplex)
    except Exception as e:
        raise FinalizeError(f"Word не зміг оновити '{os.path.basename(path)}' ({e})") from e
    finally:
        try:
            if doc is not None:
                doc.Close(False)
            word.Quit()
        except Exception:
            pass
        release()


def finalize_without_word(path):
    """ЗМІСТ оновиться, коли Word відкриє файл."""
    doc = Document(path)
    enable_update_fields_on_open(doc)
    doc.save(path)
