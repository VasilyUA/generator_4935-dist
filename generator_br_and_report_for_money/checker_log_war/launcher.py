"""Файл "Порівняти з ЖБД.bat" у теці витягів з ЖБД (output/logwar): подвійний
клік - питання про теку ЖБД і звіт Word про різницю (compare_extracts.py).

На комп'ютері з цією програмою .bat запускає її. На іншому - Python і звірку з
python_portable.zip (portable.py), що лежить поруч."""
import os

from checker_log_war.portable import PORTABLE_NAME, PYTHON_FOLDER, write_portable
from utils.logging_utils import print_yellow

LAUNCHER_NAME = "Порівняти з ЖБД.bat"
_PROJECT_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def _has_extracts(folder):
    from checker_log_war.extract_comparison import EXTRACT_FILENAME_RE
    return any(EXTRACT_FILENAME_RE.match(name) for name in os.listdir(folder))


def _message(text):
    """Команда .bat, що друкує text жовтим: сам .bat - лише латиницею, тож літери
    - кодами, а показує їх PowerShell."""
    codes = "".join(char if char.isascii() and char not in "'%" else f"\\u{ord(char):04x}" for char in text)
    return ("powershell -NoProfile -Command \"[Console]::OutputEncoding = [Text.Encoding]::UTF8; "
            f"Write-Host -ForegroundColor Yellow ([regex]::Unescape('{codes}'))\"")


def launcher_text(project_dir=_PROJECT_DIR):
    """Текст .bat - лише латиницею (cmd читає .bat у кодовій сторінці консолі,
    українські написи друкує сам Python). Проєкт шукається поруч (тека витягів -
    project/output/logwar), а якщо теку витягів перенесли - за повним шляхом,
    коли він без кирилиці. Немає проєкту чи його Python - python_portable.zip."""
    lines = [
        "@echo off",
        "rem Compare the combat log extracts in this folder with the combat log files (Word report).",
        "setlocal",
        'set "PROJECT=%~dp0..\\.."',
    ]
    absolute = os.path.abspath(project_dir)
    if absolute.isascii() and '"' not in absolute and "%" not in absolute:
        lines.append(f'if not exist "%PROJECT%\\checker_log_war\\compare_extracts.py" set "PROJECT={absolute}"')
    lines += [
        'if not exist "%PROJECT%\\checker_log_war\\compare_extracts.py" goto portable',
        'set "PY=%PROJECT%\\..\\venv\\Scripts\\python.exe"',
        '"%PY%" -V >nul 2>nul || goto portable',
        'pushd "%PROJECT%"',
        '"%PY%" -m checker_log_war.compare_extracts "%~dp0."',
        "popd",
        "goto end",
        "",
        ":portable",
        "rem No project or Python on this computer: both are in the zip next to this file. It is unpacked",
        "rem to a temporary folder that is deleted afterwards - nothing is installed.",
        f'if not exist "%~dp0{PORTABLE_NAME}" goto missing',
        "echo Please wait...",
        # Теки, що лишились, бо вікно закрили хрестиком. Тека звірки, яка ще працює, не перейменовується.
        'for /d %%D in ("%TEMP%\\logwar_run_*") do ren "%%D" "old_%%~nxD" >nul 2>nul',
        'for /d %%D in ("%TEMP%\\old_logwar_run_*") do rmdir /s /q "%%D" >nul 2>nul',
        'set "WORK=%TEMP%\\logwar_run_%RANDOM%%RANDOM%"',
        'mkdir "%WORK%" || goto broken',
        # Копія й відносна назва: tar не розуміє кирилиці в шляху.
        f'copy /b /y "%~dp0{PORTABLE_NAME}" "%WORK%\\p.zip" >nul || goto broken',
        'pushd "%WORK%"',
        '"%SystemRoot%\\System32\\tar.exe" -xf p.zip 2>nul'
        ' || powershell -NoProfile -Command "Expand-Archive -Force p.zip ." >nul 2>nul',
        "popd",
        f'if not exist "%WORK%\\{PYTHON_FOLDER}\\program\\checker_log_war\\compare_extracts.py" goto broken',
        # Не з %WORK%: Word, що відкриє звіт, тримав би цю теку, і вона б не видалилась.
        'cd /d "%SystemRoot%"',
        f'"%WORK%\\{PYTHON_FOLDER}\\python.exe" -m checker_log_war.compare_extracts "%~dp0."',
        'rmdir /s /q "%WORK%" >nul 2>nul',
        "goto end",
        "",
        ":missing",
        _message(f"На цьому комп'ютері немає програми, а поруч немає файлу {PORTABLE_NAME}. Скопіюйте його з тієї самої "
                 "папки, звідки цей файл, покладіть поруч і запустіть ще раз."),
        "goto end",
        "",
        ":broken",
        'if exist "%WORK%" rmdir /s /q "%WORK%" >nul 2>nul',
        _message(f"Не вдалось розпакувати {PORTABLE_NAME}. Скопіюйте його ще раз (він міг скопіюватись не повністю) і "
                 "перевірте, чи є на диску C: 200 МБ вільного місця."),
        "",
        ":end",
        "echo.",
        "pause",
    ]
    return "\r\n".join(lines) + "\r\n"


def write_launcher(folder, project_dir=_PROJECT_DIR):
    """Пише .bat і python_portable.zip у folder, якщо там є витяги з ЖБД.
    Повертає шлях .bat або ""."""
    if not os.path.isdir(folder) or not _has_extracts(folder):
        return ""
    try:
        write_portable(folder)
    except Exception as error:
        print_yellow(f"Не вдалось підготувати {PORTABLE_NAME} ({error}): «{LAUNCHER_NAME}» працюватиме лише на цьому "
                     "комп'ютері.")
    path = os.path.join(folder, LAUNCHER_NAME)
    with open(path, "w", encoding="ascii", newline="") as file:
        file.write(launcher_text(project_dir))
    return path
