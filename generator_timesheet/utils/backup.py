import os
import shutil

from constants import ARCHIVE_DIR
from content.daily_report_reader import latest_report_date


def long_path(path):
    """path без обмеження Windows у 260 знаків: копія лежить глибше за сам файл,
    а назви книг addons і рапортів підрозділів бувають дуже довгі."""
    path = os.path.abspath(path)
    return f"\\\\?\\{path}" if os.name == "nt" and not path.startswith("\\\\") else path


def copy_resources_and_output(target_dir, resources_dir, output_dir, skip=()):
    """Копіює resources_dir і output_dir у target_dir. skip - назви тек, яких не
    копіювати. Lock-файли Office ("~$...") пропускаються: поки документ
    відкритий, прочитати їх не можна, і через них падала б уся копія. Теки
    output_dir може ще не бути."""
    ignore = shutil.ignore_patterns("~$*", *skip)
    target_dir, resources_dir, output_dir = map(long_path, (target_dir, resources_dir, output_dir))
    shutil.copytree(resources_dir, os.path.join(target_dir, "resources"), dirs_exist_ok=True, ignore=ignore)
    if os.path.isdir(output_dir):
        shutil.copytree(output_dir, os.path.join(target_dir, "output"), dirs_exist_ok=True, ignore=ignore)


def backup_resources_and_output(destination_root, report_dir, resources_dir, output_dir):
    """Копіює поточні resources_dir і output_dir у нову підтеку destination_root,
    названу датою найпізнішого рапорту в report_dir (дд.мм.рррр, як у назвах
    рапортів). Це ручний знімок стану (напр. перед новим місяцем): самі теки
    лишаються на місці для наступного прогону. Повторний запуск за ту саму
    дату дописує й перезаписує файли, а не падає. Архів минулих місяців
    (ARCHIVE_DIR) не копіюється: він і так копія.

    Повертає шлях нової підтеки або None, якщо в report_dir немає жодного
    рапорту з датою в назві (нема як назвати підтеку - нічого не копіюється)."""
    date_value = latest_report_date(report_dir)
    if date_value is None:
        return None
    target_dir = os.path.join(destination_root, date_value.strftime("%d.%m.%Y"))
    copy_resources_and_output(target_dir, resources_dir, output_dir, skip=(os.path.basename(ARCHIVE_DIR),))
    return target_dir
