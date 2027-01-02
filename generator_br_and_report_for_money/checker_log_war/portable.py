"""python_portable.zip поруч із "Порівняти з ЖБД.bat": Python без встановлення,
його бібліотеки й сама звірка. На комп'ютері, де немає Python і цієї програми,
.bat розпаковує архів у тимчасову теку, запускає звірку й теку видаляє -
нічого не встановлюється, інтернет не потрібен (checker_log_war/launcher.py).

Архів складається з файлів Python, яким запущено програму. Python і бібліотеки
не змінюються від запуску до запуску, тож збираються один раз (_cache_path), а
код звірки щоразу дописується поточний."""
import hashlib
import io
import os
import py_compile
import re
import shutil
import sys
import tempfile
import zipfile
from importlib import metadata

from utils.logging_utils import print_yellow

PORTABLE_NAME = "python_portable.zip"
# Тека Python усередині архіву (її запускає .bat).
PYTHON_FOLDER = "python"

_PROJECT_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
# Код звірки - усе, що імпортує compare_extracts.
_PROGRAM_FILES = (
    "checker_log_war/__init__.py", "checker_log_war/compare_extracts.py",
    "checker_log_war/comparison_report.py", "checker_log_war/comparison_rows.py",
    "checker_log_war/extract_comparison.py", "checker_log_war/text_changes.py",
    "utils/__init__.py", "utils/logging_utils.py", "utils/folder_picker.py",
)
_LIBRARIES = ("InquirerPy", "python-docx", "colorama")

_BUILD = 1  # змінити, коли міняється склад архіву, - щоб він зібрався заново
_SKIPPED_FOLDERS = {
    "__pycache__", "site-packages", "test", "tests", "idlelib", "lib2to3", "ensurepip", "venv", "turtledemo",
    "pydoc_data", "includes", "isoschematron", "tzdata", "demos", "msgs",
}
# Чого звірка не потребує (мережа, бази даних) - разом понад 8 МБ.
_SKIPPED_DLLS = re.compile(r"^(libcrypto|libssl|_ssl|_hashlib|sqlite3|_sqlite3|_msi|winsound|_test|_ctypes_test|.*\.cat$)", re.IGNORECASE)
_CODE_ONLY = {".py", ".pyi", ".typed", ""}
_LIBRARY_DATA = {".pyd", ".dll", ".docx", ".xml", ".json"}


def _files(folder):
    """(шлях відносно folder, повний шлях) усіх файлів, крім _SKIPPED_FOLDERS."""
    for path, folders, names in os.walk(folder):
        folders[:] = sorted(name for name in folders if name.lower() not in _SKIPPED_FOLDERS)
        for name in sorted(names):
            full = os.path.join(path, name)
            yield os.path.relpath(full, folder).replace("\\", "/"), full


def _library_distributions(names=_LIBRARIES):
    """Бібліотеки names і все, що потрібно їм самим."""
    found, queue = {}, list(names)
    while queue:
        distribution = metadata.distribution(queue.pop())
        key = distribution.metadata["Name"].lower()
        if key in found:
            continue
        found[key] = distribution
        queue += [re.match(r"[\w.\-]+", line).group() for line in distribution.requires or () if "extra ==" not in line]
    return [found[key] for key in sorted(found)]


def _library_files(distribution):
    """(назва в архіві, повний шлях) файлів бібліотеки."""
    for file in distribution.files or ():
        name = str(file).replace("\\", "/")
        folders = set(name.split("/")[:-1])
        if name.startswith("..") or folders & _SKIPPED_FOLDERS:
            continue
        if any(folder.endswith(".dist-info") for folder in folders):
            if name.endswith("/METADATA"):  # версію бібліотека питає в себе самої
                yield name, str(file.locate())
        elif os.path.splitext(name)[1] in _LIBRARY_DATA | {".py"}:
            yield name, str(file.locate())


def _add(archive, name, path, scratch):
    """Файл у архів; .py - уже скомпільованим, щоб не робити цього при кожному запуску."""
    if not name.endswith(".py"):
        archive.write(path, name)
        return
    py_compile.compile(path, cfile=scratch, dfile=name, doraise=True,
                       invalidation_mode=py_compile.PycInvalidationMode.UNCHECKED_HASH)
    archive.write(scratch, name + "c")


def _build_python(path):
    """Python із бібліотеками, без коду звірки -> архів path."""
    base, version = sys.base_prefix, f"python{sys.version_info.major}{sys.version_info.minor}"
    scratch = path + ".pyc"
    code = io.BytesIO()  # увесь код одним файлом: розпакувати його швидше, ніж тисячу дрібних
    with (zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as archive,
          zipfile.ZipFile(code, "w", zipfile.ZIP_DEFLATED) as library):
        for name in ("python.exe", f"{version}.dll", "vcruntime140.dll", "vcruntime140_1.dll"):
            archive.write(os.path.join(base, name), f"{PYTHON_FOLDER}/{name}")
        # Звідси Python бере код - і нізвідки більше, навіть якщо на комп'ютері є свій Python.
        archive.writestr(f"{PYTHON_FOLDER}/{version}._pth", "code.zip\nDLLs\nlibraries\nprogram\n")
        for name, full in _files(os.path.join(base, "DLLs")):
            if not _SKIPPED_DLLS.match(name):
                archive.write(full, f"{PYTHON_FOLDER}/DLLs/{name}")
        for folder in ("tcl8.6", "tk8.6"):  # вікно вибору теки
            for name, full in _files(os.path.join(base, "tcl", folder)):
                archive.write(full, f"{PYTHON_FOLDER}/tcl/{folder}/{name}")
        for name, full in _files(os.path.join(base, "Lib")):
            if name.endswith(".py"):
                _add(library, name, full, scratch)
        for distribution in _library_distributions():
            files = list(_library_files(distribution))
            code_only = all(os.path.splitext(name)[1] in _CODE_ONLY for name, _full in files)
            for name, full in files:
                if code_only:
                    _add(library, name, full, scratch)
                else:  # свої шаблони й .pyd бібліотека читає лише зі звичайних файлів
                    _add(archive, f"{PYTHON_FOLDER}/libraries/{name}", full, scratch)
        library.close()
        archive.writestr(f"{PYTHON_FOLDER}/code.zip", code.getvalue(), zipfile.ZIP_STORED)
    if os.path.exists(scratch):
        os.remove(scratch)


def _cache_path():
    versions = [f"{item.metadata['Name']} {item.version}" for item in _library_distributions()]
    key = hashlib.sha256("\n".join([str(_BUILD), sys.version, *versions]).encode()).hexdigest()[:12]
    return os.path.join(os.path.dirname(os.path.abspath(__file__)), "__pycache__", f"python_portable_{key}.zip")


def _python_archive():
    """Готовий архів Python із бібліотеками; збирається, лише якщо його ще немає."""
    path = _cache_path()
    if os.path.exists(path):
        return path
    folder = os.path.dirname(path)
    os.makedirs(folder, exist_ok=True)
    print_yellow(f"Збираю {PORTABLE_NAME} - Python без встановлення для інших комп'ютерів (один раз, до пів хвилини)...")
    with tempfile.TemporaryDirectory(dir=folder) as scratch:
        built = os.path.join(scratch, PORTABLE_NAME)
        _build_python(built)
        for name in os.listdir(folder):  # від попередньої версії Python чи бібліотек
            if name.startswith("python_portable_"):
                os.remove(os.path.join(folder, name))
        os.replace(built, path)
    return path


def write_portable(folder, project_dir=_PROJECT_DIR):
    """Кладе python_portable.zip у folder. Повертає шлях."""
    path = os.path.join(folder, PORTABLE_NAME)
    unfinished = path + ".нове"
    try:
        shutil.copyfile(_python_archive(), unfinished)
        with zipfile.ZipFile(unfinished, "a", zipfile.ZIP_DEFLATED) as archive:
            for name in _PROGRAM_FILES:
                archive.write(os.path.join(project_dir, name), f"{PYTHON_FOLDER}/program/{name}")
        os.replace(unfinished, path)
    finally:
        if os.path.exists(unfinished):
            os.remove(unfinished)
    return path
