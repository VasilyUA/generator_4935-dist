"""Збереження resources/ і output/ в іншу теку - копіювання, а не
переміщення (як «Зберегти resources та output в іншій папці?» у
generator_timesheet): самі теки лишаються на місці для наступного запуску.

Будова: <обрана тека>/Обов'язки_дд.мм.рррр/v1, v2, … - кожне збереження
за день - нова версія, або (на вибір користувача) перезапис наявної."""
import os
import re
import shutil

BACKUP_PREFIX = "Обов'язки_"
_VERSION_RE = re.compile(r"^v(\d+)$")
# Тека дня (апостроф будь-який - назву могли переписати вручну).
_DATED_RE = re.compile(r"^Обов['’ʼ`]язки_\d{2}\.\d{2}\.\d{4}$")
# Файли-замки Word/Excel ("~$назва.docx") поки документ відкритий - копіювати їх
# немає сенсу, а відкритий замок зірвав би копіювання.
_SKIP = shutil.ignore_patterns("~$*")
_TEMP_SUFFIX = ".зберігаю"


def backup_root(folder):
    """Тека, у якій лежать теки днів. Якщо у вікні вибору обрали саму теку
    дня (Обов'язки_дд.мм.рррр) чи версію в ній (vN) - її батьківська: інакше
    вийшло б Обов'язки_…/Обов'язки_…/v1, а наявних версій програма б не побачила."""
    path = os.path.normpath(folder)
    if _VERSION_RE.match(os.path.basename(path)) and _DATED_RE.match(os.path.basename(os.path.dirname(path))):
        path = os.path.dirname(path)
    if _DATED_RE.match(os.path.basename(path)):
        path = os.path.dirname(path)
    return path


def dated_folder(destination_root, day):
    """Тека збережень за день: <destination_root>/Обов'язки_дд.мм.рррр."""
    return os.path.join(destination_root, f"{BACKUP_PREFIX}{day:%d.%m.%Y}")


def list_versions(dated_dir):
    """→ назви наявних версій ("v1", "v2", …) за зростанням номера."""
    if not os.path.isdir(dated_dir):
        return []
    numbers = [int(match.group(1)) for name in os.listdir(dated_dir)
               if (match := _VERSION_RE.match(name)) and os.path.isdir(os.path.join(dated_dir, name))]
    return [f"v{number}" for number in sorted(numbers)]


def next_version(versions):
    """["v1", "v3"] → "v4"; [] → "v1"."""
    numbers = [int(name[1:]) for name in versions]
    return f"v{max(numbers, default=0) + 1}"


def save_version(target_dir, resources_dir, output_dir):
    """Копіює resources_dir і output_dir у target_dir/resources і …/output
    (теки, якої немає, пропускає). target_dir уже є (перезапис версії) -
    його вміст замінюється повністю. Спершу все копіюється в сусідню
    тимчасову теку і лише потім замінює стару версію - збій копіювання
    (файл зайнятий, нема місця) стару версію не знищить. → target_dir."""
    temp_dir = target_dir + _TEMP_SUFFIX
    if os.path.exists(temp_dir):
        shutil.rmtree(temp_dir)
    os.makedirs(temp_dir)
    try:
        for source in (resources_dir, output_dir):
            if os.path.isdir(source):
                shutil.copytree(source, os.path.join(temp_dir, os.path.basename(source)), ignore=_SKIP)
    except BaseException:
        shutil.rmtree(temp_dir, ignore_errors=True)
        raise
    if os.path.exists(target_dir):
        shutil.rmtree(target_dir)
    os.replace(temp_dir, target_dir)
    return target_dir
