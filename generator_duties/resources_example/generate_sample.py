"""Створює ПРИКЛАД resources/ з вигаданими даними (ті самі синтетичні штат,
зразок і сторінка Статуту, що й у тестах - tests/duties_fixtures.py) і книгу
налаштувань НАЛАШТУВАННЯ.xlsx, щоб було видно структуру файлів. Не чіпає resources/, якщо вона вже існує.
Запуск: python resources_example/generate_sample.py (з кореня проєкту).

Після цього: python index.py → «Оновити таблицю обов'язків зі штату», потім
«Згенерувати документи». Справжні штат, зразок і Статут - див. README.md."""
import importlib.util
import os
import sys

_PROJECT_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
RESOURCES_DIR = os.path.join(_PROJECT_DIR, "resources")
sys.path.insert(0, _PROJECT_DIR)

from utils.settings_book import default_settings, write_settings  # noqa: E402 - після sys.path

SETTINGS_FILE = "НАЛАШТУВАННЯ.xlsx"


def _load_fixtures():
    path = os.path.join(_PROJECT_DIR, "tests", "duties_fixtures.py")
    spec = importlib.util.spec_from_file_location("duties_sample_fixtures", path)
    if spec is None or spec.loader is None:
        raise ImportError(f"Не вдалось завантажити {path}")
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


def main():
    if os.path.exists(RESOURCES_DIR):
        print(f"{RESOURCES_DIR} вже існує - нічого не роблю.")
        return
    fixtures = _load_fixtures()
    os.makedirs(RESOURCES_DIR)
    fixtures.write_roster(os.path.join(RESOURCES_DIR, "Штат приклад.xlsx"))
    fixtures.write_sample(os.path.join(RESOURCES_DIR, "Зразки приклад.docx"))
    fixtures.write_statute(os.path.join(RESOURCES_DIR, "Статут приклад.htm"))
    write_settings(os.path.join(RESOURCES_DIR, SETTINGS_FILE),
                   {**default_settings(), **fixtures.DATA_EXAMPLE, "lantern": fixtures.LANTERN_EXAMPLE})
    print(f"Створено приклад {RESOURCES_DIR} (вигадані дані). Запустіть python index.py.")


if __name__ == "__main__":
    main()
