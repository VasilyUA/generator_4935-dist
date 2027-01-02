from constants import SEQUENCE_HIGHER_COMMANDER, SHORT_UNIT_BATTALION, SHORT_UNIT_BRIGADE, NUMBER_OF_DOCUMENTS_BRS_EVERY_WEEK
from utils.date_utils import date_to_str, get_bat_order_ending_on, get_bat_period_and_variant
from content.br_helpers import get_number_br
from content.br_task_order_text import BR_TASK_SECTION_TEMPLATE, TASK_ORDER_VARIANTS
from content.officials import is_vacant_title
from content.text_variants import tasks_on, weekly_variant_index
from formatting.docx_utils import add_combat_log_extract_table, save_combat_log_extract_war, setup_combat_log_extract_document

POINT_6_HEADING = (
    "6. Відомості про виконання бойового (спеціального) завдання, ведення бойових дій (бою), "
    "у тому числі за придані (підтримуючі) підрозділи."
)


def generate_documents_combat_log_extract_war_every_week(doc, col_name, commander_data):
    """Щотижневий витяг з ЖБД за col_name: дата з власним БР бат - повний витяг
    (пункти 4, 5, 6); дата без нього, на яку закінчується період тижневого БР
    (останній день місяця) - витяг лише з пунктом 6, а в назві файлу - номер БР,
    про виконання якого він звітує (див. generate_main_combat_log_extract_war_every_week)."""
    safe_col_name = date_to_str(col_name)
    setup_combat_log_extract_document(doc, safe_col_name)
    generate_main_combat_log_extract_war_every_week(doc, safe_col_name)
    save_combat_log_extract_war(
        # Суфікс - як у назві самого БР ("№N ЗАВДАННЯ дд.мм.рррр"; колись - " ЩОТИЖНЕВА").
        doc, safe_col_name, commander_data, NUMBER_OF_DOCUMENTS_BRS_EVERY_WEEK, " ЗАВДАННЯ",
        number=_file_number(safe_col_name),
    )


def _has_own_bat(safe_col_name):
    return bool(NUMBER_OF_DOCUMENTS_BRS_EVERY_WEEK.get(safe_col_name, {}).get('бат'))


def _file_number(safe_col_name):
    """Номер у назві файлу витягу: власний БР бат дати; без нього (витяг лише з
    пунктом 6) - номер БР, про виконання якого звітує пункт 6."""
    if not _has_own_bat(safe_col_name):
        order_date = get_bat_order_ending_on(safe_col_name, NUMBER_OF_DOCUMENTS_BRS_EVERY_WEEK)
        if order_date is not None:
            return get_number_br(order_date).get('бат')
    return get_number_br(safe_col_name).get('бат')


def _tasks_text_for(variant_index, order_date, log_date):
    """Перелік завдань ЗАВДАННЯ: variant_index - за датою БР бат ("по черзі");
    обраний у терміналі варіант - замість нього (той самий, що й у ЗАВДАННЯ).
    Заступника, на чиїй посаді в день БР order_date нікого, немає - як і в самому
    ЗАВДАННЯ (рішення користувача 26.12.2026). Позиції - ті, що діють на дату
    витягу log_date."""
    variant_index = weekly_variant_index(variant_index)
    tasks = TASK_ORDER_VARIANTS[variant_index] if variant_index < len(TASK_ORDER_VARIANTS) else []
    if not tasks:
        tasks = TASK_ORDER_VARIANTS[0]
    tasks = [(role, text) for role, text in tasks if not is_vacant_title(role, SEQUENCE_HIGHER_COMMANDER, order_date)]
    return "\n".join(f"{role}. {text}" for role, text in tasks_on(tasks, log_date))


def _execution_report(safe_col_name, unit):
    """Зміст пункту 6 (після "...") - звіт про БР, чий період закінчується САМЕ
    safe_col_name, датований цим днем; "...", якщо такого БР немає."""
    order_date = get_bat_order_ending_on(safe_col_name, NUMBER_OF_DOCUMENTS_BRS_EVERY_WEEK)
    if order_date is None:
        return "...\n"
    order_number = get_number_br(order_date).get('бат')
    period_text, variant_index = get_bat_period_and_variant(order_date, NUMBER_OF_DOCUMENTS_BRS_EVERY_WEEK)
    return (
        f"{safe_col_name} відповідно до бойового розпорядження командира {unit} №{order_number} від {order_date}, "
        f"за період {period_text}, підрозділи здійснили:\n"
        + _tasks_text_for(variant_index, order_date, safe_col_name)
        + "\n..."
    )


def generate_main_combat_log_extract_war_every_week(doc, safe_col_name):
    """Пункти 4 і 5 - БР бат, виданий safe_col_name: уся їх інформація береться з
    того самого джерела, що й документ ЗАВДАННЯ (generate_documents_br_weekly_task.py):
    пункт 3 (BR_TASK_SECTION_TEMPLATE) і перелік завдань підрозділам після НАКАЗАВ
    (TASK_ORDER_VARIANTS), без ПІБ особового складу. Період і варіант переліку - за
    ФАКТИЧНИМИ датами БР бат (див. get_bat_period_and_variant).

    Пункт 6 (відомості про виконання) - звіт про тижневий БР, чий період
    закінчується САМЕ safe_col_name (get_bat_order_ending_on), датований цим днем:
    - посеред місяця це попередній БР: витяг за 07.07 звітує про БР від 01.07
      (період з 01.07 по 07.07) - разом із пунктами 4 і 5 нового БР того ж дня;
    - БР від 1-го числа починає новий період того ж дня, а період останнього БР
      минулого місяця закінчився напередодні - пункт 6 витягу за 01.11 порожній
      ("..."), так само як і в найпершого БР обліку;
    - останній день місяця без нового БР (БР від 28.10 - період з 29.10 по 31.10):
      витяг за 31.10 містить лише пункт 6 - пунктів 4 і 5 у ньому немає, бо
      нового розпорядження цього дня не видавали. process_generate_br.py
      створює такий витяг лише тоді, коли get_bat_order_ending_on щось знаходить."""
    unit = f"{SHORT_UNIT_BATTALION} {SHORT_UNIT_BRIGADE}"
    point_6 = f"{POINT_6_HEADING}\n...\n" + _execution_report(safe_col_name, unit)
    if not _has_own_bat(safe_col_name):
        add_combat_log_extract_table(doc, safe_col_name, "...\n" + point_6)
        return

    num_bat = get_number_br(safe_col_name)
    order_entry = NUMBER_OF_DOCUMENTS_BRS_EVERY_WEEK.get(safe_col_name, {})
    order_refs = {
        'brg_ref': order_entry.get('посилання_брг') or '___',
        'bat_ref': order_entry.get('посилання_бат') or '___',
    }
    period_text, variant_index = get_bat_period_and_variant(safe_col_name, NUMBER_OF_DOCUMENTS_BRS_EVERY_WEEK)

    text = (
        "...\n"
        "4. Коротке викладення отриманого бойового завдання (розпорядження) (у тому числі його номер та дата).\n"
        f"{BR_TASK_SECTION_TEMPLATE.format(unit=unit, brigade=SHORT_UNIT_BRIGADE, **order_refs)}"
        "\n...\n"
        f"5. Рішення командира військової частини ({unit}) та бойові завдання, поставлені підпорядкованим частинам (підрозділам).\n"
        "...\n"
        f"На виконання бойового розпорядження командира {unit} №{num_bat.get('бат')} від {safe_col_name}, для виконання завдань в період {period_text}, здійснити:\n"
        + _tasks_text_for(variant_index, safe_col_name, safe_col_name)
        + "\n...\n"
        + point_6
    )
    add_combat_log_extract_table(doc, safe_col_name, text)
