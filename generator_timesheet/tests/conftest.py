import builtins
import io
import os
import sys
from pathlib import Path

_PROJECT_DIR = Path(__file__).resolve().parent.parent
sys.path.append(str(_PROJECT_DIR))

# Жоден тест не пише й не видаляє в справжньому output/ користувача: такий
# запис падає з поясненням, а не тихо псує файл. Реальний випадок 22.12.2026:
# тест звірки відомостей без розбіжностей прибрав аркуш "Відомості
# підрозділів" зі справжнього output/mis_match.xlsx.
_REAL_OUTPUT = os.path.normcase(os.path.realpath(_PROJECT_DIR / "output"))


def _refuse_real_output(path, action):
    try:
        target = os.path.normcase(os.path.realpath(os.fsdecode(os.fspath(path))))
    except TypeError:  # дескриптор файлу тощо
        return
    if target == _REAL_OUTPUT or target.startswith(_REAL_OUTPUT + os.sep):
        raise RuntimeError(f"Тест намагається змінити справжній output/ ({action}: {target}) - "
                           "передайте шлях у tmp_path чи підмініть константу через monkeypatch.")


_io_open = io.open


def _guarded_open(file, mode="r", *args, **kwargs):
    if not isinstance(file, int) and any(flag in mode for flag in "wax+"):
        _refuse_real_output(file, f"open({mode})")
    return _io_open(file, mode, *args, **kwargs)


def _guarded(name):
    original = getattr(os, name)

    def guarded(path, *args, **kwargs):
        _refuse_real_output(path, name)
        if name in ("rename", "replace") and args:
            _refuse_real_output(args[0], name)
        return original(path, *args, **kwargs)
    return guarded


builtins.open = io.open = _guarded_open
for _name in ("remove", "unlink", "rename", "replace", "rmdir"):
    setattr(os, _name, _guarded(_name))

# Логіка табеля перевіряється на стандартних статусах (utils/default_statuses.py),
# а не на тих, що користувач налаштував у resources/НАЛАШТУВАННЯ.xlsx: інакше
# зміна кольору чи виплати статусу в Excel ламала б тести (constants.py).
os.environ["TIMESHEET_STATUSES_FROM_CODE"] = "1"


def pytest_sessionstart(session):
    # constants.py/index.py читають resources/... відносно generator_timesheet/,
    # тож cwd під час тестів має бути цією директорією - незалежно від того,
    # звідки саме запущено pytest (той самий підхід, що й у сусідніх проєктах).
    os.chdir(_PROJECT_DIR)
