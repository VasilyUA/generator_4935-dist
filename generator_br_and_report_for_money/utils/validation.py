import re

from utils import settings_book as sb
from utils.logging_utils import print_green
from constants import HIGHER_COMMANDER_TITLE, SETTINGS_FILE_NAME

_KSP_CITY_RE = re.compile(r"^[А-ЩЬЮЯҐЄІЇа-щьюяґєіїA-Za-z\s\-'’]+$")
_KSP_COORDINATES_RE = re.compile(r"^\d{2}[A-Z]\s[A-Z]{2}\s\d{5}\s\d{5}$")


def validate_battalion_commander_exists(rows_with_data, file_path=None, tvo_rows=()):
    """Перевіряє, що серед посад (колонка B, 'ПОСАДА') є 'Командир батальйону' —
    від цього залежить find_higher_commander і, відповідно, вся генерація.
    Штатного немає, а в книзі налаштувань є ТВО командира батальйону, що діє
    (tvo_rows - content/officials.tvo_rows) - теж гаразд."""
    if any(row.get('ПОСАДА') == HIGHER_COMMANDER_TITLE for row in rows_with_data):
        return
    if any(row.get('ПОСАДА') == HIGHER_COMMANDER_TITLE for row in tvo_rows):
        return
    location = f" у файлі {file_path}" if file_path else ""
    raise ValueError(
        f"Не знайдено посаду '{HIGHER_COMMANDER_TITLE}' (колонка B){location}. "
        f"Перевірте, що така людина є в списку особового складу, або, якщо штатного немає, впишіть ТВО "
        f"(НАЛАШТУВАННЯ.xlsx, аркуш «Доведення», таблиця «Хто ознайомлюється»: скорочена посада КБ, "
        f"«ТВО» - Так)."
    )


def validated_ksp(city, coordinates, settings_path=SETTINGS_FILE_NAME):
    """(населений пункт, координати) КСП для БР - з книги налаштувань (аркуш
    "Загальні", рядки "Населений пункт КСП" і "Координати КСП"; колись -
    питання в терміналі при кожному запуску, підтверджено користувачем:
    перенесено в книгу). Порожньо чи не той формат - зупинка з червоним
    поясненням, що й де вписати (sb.stop), як і для інших помилок книги."""
    city = " ".join(str(city or "").split())
    coordinates = " ".join(str(coordinates or "").split()).upper()
    problems = []
    if not city:
        problems.append("не вказано «Населений пункт КСП»")
    elif not _KSP_CITY_RE.match(city):
        problems.append(f"«Населений пункт КСП» - «{city}»: дозволені лише літери, пробіл, дефіс і апостроф")
    if not coordinates:
        problems.append("не вказано «Координати КСП»")
    elif not _KSP_COORDINATES_RE.match(coordinates):
        problems.append(f"«Координати КСП» - «{coordinates}»: потрібен формат MGRS, напр. 36T TT 12345 67890")
    if problems:
        raise sb.stop(
            f"У книзі налаштувань (аркуш «Загальні», таблиця «Загальні») {'; '.join(problems)}. "
            "Без цього бойові розпорядження не сформувати.",
            sb.fix_in_book_steps(settings_path),
        )
    print_green(f"КСП: {city} {coordinates} (з книги налаштувань).")
    return city, coordinates
