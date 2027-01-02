import locale
import os
import subprocess
import sys
import zipfile
from pathlib import Path

import pytest

sys.path.append(str(Path(__file__).resolve().parent.parent))
sys.path.append(str(Path(__file__).resolve().parent))

from checker_log_war import launcher, portable
from test_log_war_extract_comparison import _extract, _log_war

pytestmark = pytest.mark.skipif(sys.platform != "win32", reason="лише Windows")
_NO_PROGRAM = "C:\\немає програми"


def _other_computer(temp):
    """Середовище комп'ютера без Python: лише сам Windows."""
    windows = os.environ["SystemRoot"]
    return {
        "SystemRoot": windows, "SystemDrive": os.environ["SystemDrive"], "ComSpec": os.environ["ComSpec"],
        "PATH": f"{windows}\\System32;{windows};{windows}\\System32\\WindowsPowerShell\\v1.0", "TEMP": str(temp), "TMP": str(temp),
    }


def _run_bat(path, temp):
    result = subprocess.run(f'"{os.environ["ComSpec"]}" /c ""{path}""', env=_other_computer(temp), cwd=os.environ["SystemRoot"],
                            stdin=subprocess.DEVNULL, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, timeout=120)
    return result.stdout


@pytest.fixture
def folder(tmp_path):
    """Папка витягів на іншому комп'ютері: кирилиця, пробіли й дужки в шляху."""
    folder = tmp_path / "ДАНІ (копія) & етап" / "output" / "logwar"
    folder.mkdir(parents=True)
    (tmp_path / "Іван Temp").mkdir()
    return folder


def _write_launcher(folder):
    name = _extract(str(folder), "02.11.2026")
    path = launcher.write_launcher(str(folder))
    Path(path).write_text(launcher.launcher_text(_NO_PROGRAM), encoding="ascii", newline="")
    return path, folder / name


def test_portable_python_compares_without_anything_from_this_computer(tmp_path, folder):
    """Регресія: на комп'ютері без Python і програми .bat показував лише "The
    system cannot find the path specified"."""
    _write_launcher(folder)
    log_war_dir = tmp_path / "Листопад"
    log_war_dir.mkdir()
    _log_war(str(log_war_dir), "02.11.2026")
    with zipfile.ZipFile(folder / portable.PORTABLE_NAME) as archive:
        archive.extractall(tmp_path / "Іван Temp")
    python = tmp_path / "Іван Temp" / portable.PYTHON_FOLDER / "python.exe"
    code = (
        "import os, sys, tkinter\n"
        "from checker_log_war.compare_extracts import run\n"
        "import utils.folder_picker\n"
        "sys.stdout.reconfigure(encoding='utf-8')\n"
        "window = tkinter.Tk(); window.withdraw(); window.destroy()\n"
        "assert run(sys.argv[1], sys.argv[2], open_report=False)\n"
        "home = os.path.dirname(sys.executable).lower()\n"
        "files = [getattr(module, '__file__', None) or home for module in list(sys.modules.values())]\n"
        "print('чужі:', [file for file in files if not file.lower().startswith(home)])\n"
    )
    result = subprocess.run([str(python), "-c", code, str(folder), str(log_war_dir)], env=_other_computer(tmp_path / "Іван Temp"),
                            stdout=subprocess.PIPE, stderr=subprocess.STDOUT, timeout=120)
    output = result.stdout.decode("utf-8", "replace")
    assert result.returncode == 0, output
    assert "Розбіжностей немає." in output and "чужі: []" in output
    assert (folder / "Різниця з ЖБД (Листопад).docx").exists()


def test_launcher_unpacks_the_program_and_leaves_nothing_behind(tmp_path, folder):
    path, extract = _write_launcher(folder)
    extract.unlink()  # без витягів звірка закінчується до запитань (у тесті немає консолі)
    temp = tmp_path / "Іван Temp"
    (temp / "logwar_run_1" / "python").mkdir(parents=True)  # лишилась, бо вікно закрили хрестиком
    output = _run_bat(path, temp).decode(locale.getpreferredencoding(False), "replace")
    assert "немає витягів з ЖБД" in output
    assert os.listdir(temp) == []


@pytest.mark.parametrize("size, expected", [(None, "поруч немає файлу python_portable.zip"), (1000, "Не вдалось розпакувати python_portable.zip")])
def test_launcher_explains_what_to_do_without_the_archive(tmp_path, folder, size, expected):
    path, _extract_path = _write_launcher(folder)
    archive = folder / portable.PORTABLE_NAME
    data = archive.read_bytes()
    archive.unlink()
    if size:
        archive.write_bytes(data[:size])
    assert expected in _run_bat(path, tmp_path / "Іван Temp").decode("utf-8", "replace")
    assert os.listdir(tmp_path / "Іван Temp") == []


def test_archive_is_built_once_and_always_has_the_current_program(tmp_path, monkeypatch):
    built = []

    def build(path):
        built.append(path)
        with zipfile.ZipFile(path, "w") as archive:
            archive.writestr("python/python.exe", "x")

    cache = tmp_path / "cache" / "python_portable_new.zip"
    monkeypatch.setattr(portable, "_cache_path", lambda: str(cache))
    monkeypatch.setattr(portable, "_build_python", build)
    cache.parent.mkdir()
    (cache.parent / "python_portable_old.zip").write_bytes(b"")
    project = tmp_path / "project"
    for name in portable._PROGRAM_FILES:
        (project / name).parent.mkdir(parents=True, exist_ok=True)
        (project / name).write_text("перша", encoding="utf-8")

    program = f"python/program/{portable._PROGRAM_FILES[1]}"
    for text in ("перша", "друга"):
        (project / portable._PROGRAM_FILES[1]).write_text(text, encoding="utf-8")
        with zipfile.ZipFile(portable.write_portable(str(tmp_path), str(project))) as archive:
            assert archive.read(program).decode("utf-8") == text
            assert "python/python.exe" in archive.namelist()
    assert len(built) == 1
    assert os.listdir(cache.parent) == [cache.name]
    assert not [name for name in os.listdir(tmp_path) if name.endswith(".нове")]


def test_launcher_is_written_even_when_the_archive_cannot_be_built(tmp_path, monkeypatch, capsys):
    def fail(folder):
        raise PermissionError("немає доступу")

    monkeypatch.setattr(launcher, "write_portable", fail)
    _extract(str(tmp_path), "02.11.2026")
    assert os.path.exists(launcher.write_launcher(str(tmp_path)))
    assert "працюватиме лише на цьому комп'ютері" in capsys.readouterr().out
