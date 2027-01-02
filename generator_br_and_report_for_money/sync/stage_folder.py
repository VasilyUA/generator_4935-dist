"""Збереження resources/ та output/ проєкту в папку етапу ("1 етап", "2 етап", ...)
наприкінці запуску - як "Зберегти resources та output в іншій папці?" у
generator_timesheet (свій код, без спільних модулів між проєктами).

Колись етап обирався на ПОЧАТКУ запуску ("Відкрити папку проєкту (з папками
етапів)?"), і вся генерація читала й писала прямо в його resources/output, з
окремою книгою номерів етапу. Тепер програма завжди працює з resources/ і
output/ самого проєкту, а етап - це лише знімок результату: збереження
створює НОВУ папку етапу з наступним номером або, якщо так обрано,
перезаписує resources/ та output/ одного з наявних етапів."""
import os
import re
import shutil

from InquirerPy.prompts.list import ListPrompt

from formatting.docx_utils import close_saved_word_documents_under
from utils.folder_picker import pick_folder
from utils.logging_utils import print_green, print_yellow
from utils.prompts import ask_yes_no as _ask_yes_no

_STAGE_FOLDER_RE = re.compile(r'^(\d+)\s*етап$', re.IGNORECASE)
STAGE_FOLDER_NAME_TEMPLATE = "{number} етап"
# Те, що зберігається в етап, - теки проєкту з цими назвами.
_SNAPSHOT_DIR_NAMES = ("resources", "output")
# "~$ОБЛІК.xlsx" - тимчасовий файл-замок Excel/Word, поки файл відкрито: він
# зайнятий і копіювати його нема чого.
_IGNORED_PATTERNS = ("~$*",)


def find_stage_folders(parent_folder):
    """Повертає [(номер, назва, повний_шлях), ...] для папок виду '1 етап',
    '2 етап', ... з parent_folder, відсортовані від більшого номера етапу до
    меншого."""
    stages = []
    for entry in os.listdir(parent_folder):
        full_path = os.path.join(parent_folder, entry)
        if not os.path.isdir(full_path):
            continue
        match = _STAGE_FOLDER_RE.match(entry)
        if match:
            stages.append((int(match.group(1)), entry, full_path))

    stages.sort(key=lambda stage: stage[0], reverse=True)
    return stages


def next_stage_folder(parent_folder):
    """Шлях папки наступного етапу в parent_folder: '1 етап', якщо етапів там
    ще немає, інакше - на один більший за найбільший наявний номер (пропуски в
    нумерації не заповнюються: після '1 етап' і '3 етап' буде '4 етап')."""
    stages = find_stage_folders(parent_folder)
    number = stages[0][0] + 1 if stages else 1
    return os.path.join(parent_folder, STAGE_FOLDER_NAME_TEMPLATE.format(number=number))


def _parent_of_stages(folder):
    """Папка з етапами: обрано саму папку етапу (напр. '2 етап') - її батьківська."""
    folder = os.path.normpath(folder)
    if _STAGE_FOLDER_RE.match(os.path.basename(folder)):
        return os.path.dirname(folder)
    return folder


def _snapshot_sources(project_dir):
    return [
        (name, os.path.join(project_dir, name)) for name in _SNAPSHOT_DIR_NAMES
        if os.path.isdir(os.path.join(project_dir, name))
    ]


def _copy_snapshot(source, target):
    shutil.copytree(source, target, ignore=shutil.ignore_patterns(*_IGNORED_PATTERNS))


def save_resources_and_output_to_stage(destination, project_dir):
    """Копіює resources/ та output/ project_dir у НОВУ папку наступного етапу
    всередині destination (next_stage_folder). Обрано саму папку етапу (напр.
    '2 етап') - новий етап створюється поряд з нею, а не всередині.

    Повертає шлях нової папки етапу або None, якщо в project_dir немає ні
    resources/, ні output/ (зберігати нічого - папка етапу не створюється)."""
    sources = _snapshot_sources(project_dir)
    if not sources:
        return None

    stage_dir = next_stage_folder(_parent_of_stages(destination))
    os.makedirs(stage_dir)
    for name, source in sources:
        _copy_snapshot(source, os.path.join(stage_dir, name))
    return stage_dir


def _busy_files(folder):
    """Файли folder, які зараз тримає інша програма (Word, Excel)."""
    busy = []
    for dirpath, _dirnames, filenames in os.walk(folder):
        for name in sorted(filenames):
            if name.startswith("~$"):
                continue
            try:
                with open(os.path.join(dirpath, name), "r+b"):
                    pass
            except OSError:
                busy.append(name)
    return busy


def _busy_explanation(stage_dir, targets):
    names = [name for target in targets for name in _busy_files(target)]
    if not names:
        return (f"етап {stage_dir} не перезаписано: одну з його тек тримає інша програма. "
                "Закрийте файли й теки цього етапу і спробуйте ще раз")
    shown = ", ".join(f"«{name}»" for name in names[:5]) + (f" і ще {len(names) - 5}" if len(names) > 5 else "")
    return (f"етап {stage_dir} не перезаписано, бо в іншій програмі (Word, Excel) відкрито: {shown}. "
            "Збережіть і закрийте файли з цього списку і спробуйте ще раз")


def overwrite_stage(stage_dir, project_dir):
    """Замінює resources/ та output/ наявної папки етапу stage_dir поточними
    resources/ та output/ project_dir; решта файлів етапу не чіпається.

    Спершу все копіюється поруч (".resources.нове"), і лише тоді старі теки
    міняються на нові: якщо копіювання зірветься чи файл етапу відкрито
    (Windows не дає перейменувати теку з відкритим файлом), етап лишається
    таким, як був, - OSError з назвами цих файлів. Документи етапу, відкриті у
    Word без незбережених правок, програма закриває сама: Word буває прихований,
    і закрити такий документ користувач не може.

    Повертає stage_dir або None, якщо в project_dir немає ні resources/, ні
    output/ (тоді етап не змінюється)."""
    sources = _snapshot_sources(project_dir)
    if not sources:
        return None

    plan = [
        (os.path.join(stage_dir, name), os.path.join(stage_dir, f".{name}.нове"), os.path.join(stage_dir, f".{name}.старе"))
        for name, _source in sources
    ]
    for target, new, old in plan:
        for leftover in (new, old):  # від попередньої спроби, що зірвалась
            shutil.rmtree(leftover, ignore_errors=True)
    try:
        for (name, source), (_target, new, _old) in zip(sources, plan):
            _copy_snapshot(source, new)
    except OSError:
        for _target, new, _old in plan:
            shutil.rmtree(new, ignore_errors=True)
        raise

    close_saved_word_documents_under(stage_dir)
    moved_aside = []
    try:
        for target, _new, old in plan:
            if os.path.exists(target):
                os.rename(target, old)
                moved_aside.append((target, old))
    except OSError as error:
        for target, old in reversed(moved_aside):
            os.rename(old, target)
        for _target, new, _old in plan:
            shutil.rmtree(new, ignore_errors=True)
        raise OSError(_busy_explanation(stage_dir, [target for target, _new, _old in plan])) from error

    for target, new, _old in plan:
        os.rename(new, target)
    for _target, _new, old in plan:
        shutil.rmtree(old, ignore_errors=True)
    return stage_dir


def _choose_stage_to_overwrite(chosen_folder):
    """Список етапів обраної папки (обрано саму папку етапу - її сусіди, вона
    за замовчуванням) -> шлях обраного етапу; None - етапів немає чи не обрано."""
    parent = _parent_of_stages(chosen_folder)
    stages = find_stage_folders(parent)
    if not stages:
        return None
    picked = os.path.normpath(chosen_folder)
    default = next((full_path for _number, _name, full_path in stages if os.path.normpath(full_path) == picked), stages[0][2])
    return ListPrompt(
        message="Оберіть етап, який перезаписати:",
        choices=[{"name": name, "value": full_path} for _number, name, full_path in stages],
        default=default,
    ).execute()


def prompt_save_to_stage_folder(project_dir):
    """Останнє питання запуску, у такому порядку (підтверджено користувачем):
    1) "Зберегти resources та output в іншій папці?" - Так;
    2) вибір папки;
    3) "Перезаписати наявний етап?" - Ні: resources/ та output/ проєкту
       копіюються в НОВУ папку наступного етапу всередині обраної папки;
    4) Так: зі списку етапів обраної папки обирається етап,
    5) і його resources/ та output/ замінюються поточними.
    Етапів в обраній папці ще немає - перезаписувати нічого: крок 3
    пропускається, одразу створюється "1 етап"."""
    if not _ask_yes_no("Зберегти resources та output в іншій папці?", False):
        return

    chosen_folder = pick_folder("Оберіть папку, куди зберегти resources та output (папку з етапами)")
    if not chosen_folder:
        print_yellow("Папку не обрано - resources та output нікуди не збережено.")
        return

    stage_to_overwrite = None
    if find_stage_folders(_parent_of_stages(chosen_folder)) and _ask_yes_no("Перезаписати наявний етап?", False):
        stage_to_overwrite = _choose_stage_to_overwrite(chosen_folder)
        if not stage_to_overwrite:
            print_yellow("Етап не обрано - resources та output нікуди не збережено.")
            return

    try:
        if stage_to_overwrite:
            stage_dir = overwrite_stage(stage_to_overwrite, project_dir)
        else:
            stage_dir = save_resources_and_output_to_stage(chosen_folder, project_dir)
    except OSError as error:
        print_yellow(f"Не вдалось зберегти resources та output: {error}")
        return

    if stage_dir is None:
        print_yellow(f"У {project_dir} немає ні resources, ні output - зберігати нічого.")
    elif stage_to_overwrite:
        print_green(f"Етап {stage_dir} перезаписано поточними resources та output.")
    else:
        print_green(f"resources та output збережено в {stage_dir}.")
