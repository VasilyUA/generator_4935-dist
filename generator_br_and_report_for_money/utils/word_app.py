"""Прихований Word, через який програма рахує аркуші рапорту й читає незвичні
.doc: окремий від Word користувача, один на весь блок shared_word(), запускається,
коли вперше потрібен, і прихованим після блоку не лишається."""
from contextlib import contextmanager

_session = None  # {"word": Word чи None} поточного shared_word()
# Після Quit Word ще 2-3 секунди виходить з пам'яті, і звільнити посилання на нього
# в цю мить - чекати весь цей час. Тому вони лежать тут, доки програма працює.
_closed = []


def _start_word():
    import pythoncom
    import win32com.client
    # Без парного CoUninitialize: воно обриває зв'язок з усіма Word і Excel
    # одразу, і запущений прихований Word лишився б працювати.
    pythoncom.CoInitialize()
    # Окремий екземпляр Word - не чіпає документів, відкритих користувачем.
    word = win32com.client.DispatchEx("Word.Application")
    word.Visible = False
    word.DisplayAlerts = 0
    return word


def _is_alive(word):
    try:
        return bool(word.Name)
    except Exception:
        return False


def _finish(word):
    """Закриває Word. Лишився відкритий документ (користувач відкрив свій, і він
    потрапив у цей Word) - показує його, а не закриває без збереження."""
    try:
        if word.Documents.Count:
            word.DisplayAlerts = -1
            word.Visible = True
            return
    except Exception:
        pass
    try:
        word.Quit(False)
    except Exception:
        pass
    _closed.append(word)


def _get_word():
    if _session["word"] is not None and not _is_alive(_session["word"]):  # Word упав посеред роботи
        _closed.append(_session["word"])
        _session["word"] = None
    if _session["word"] is None:
        _session["word"] = _start_word()
    return _session["word"]


@contextmanager
def shared_word():
    """with shared_word() as get_word: ... get_word() - той самий Word для всього
    блоку (запуск і закриття - кілька секунд). Вкладений shared_word() користується
    Word зовнішнього."""
    global _session
    if _session is not None:
        yield _get_word
        return
    _session = {"word": None}
    try:
        yield _get_word
    finally:
        word, _session = _session["word"], None
        if word is not None:
            _finish(word)
