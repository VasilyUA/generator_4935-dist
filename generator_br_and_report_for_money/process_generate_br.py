import pandas as pd
from datetime import datetime
from docx import Document
from formatting.docx_utils import create_or_clear_output_directory
from utils.date_utils import date_to_str, get_bat_order_ending_on
from content.br_helpers import find_higher_commander
from content.br_general_catalog import generate_content_br_general
from content.money_report_helpers import get_date_columns, _exclude_by_szch_started_this_month
from constants import (
    OUTPUT_DIR, OUTPUT_DIR_BR, OUTPUT_DIR_EXTRACT_BR, OUTPUT_DIR_COMBAT_LOG_EXTRACT_WAR,
    HIGHER_COMMANDER_TITLE, COMMANDER_TITLE, OUTPUT_DIR_BR_SAVE, NUMBER_OF_DOCUMENTS_BRS_EVERY_DAY,
    NUMBER_OF_DOCUMENTS_BRS_EVERY_WEEK, MONTH, YEAR,
)
from generators.generate_documents_br_every_day import generate_documents_br_general
from generators.generate_documents_br_weekly_task import generate_documents_br
from generators.generate_documents_combat_log_extract_war_every_week import generate_documents_combat_log_extract_war_every_week
from generators.generate_br_save_army import generate_documents_br_save
from generators.generate_extract_log_war_general_br_every_day import generate_extract_log_war_general_br_every_day
from generators.generate_documents_br_entry_exit import EntryExitDocuments, default_task_for
from formatting.acquaintance_sheet import missing_recipients, officials_for_run
from content.officials import officials_for
from constants import SEQUENCE
from checker_log_war.launcher import LAUNCHER_NAME, write_launcher
from content.text_variants import ROTATION, daily_fallbacks, text_variants_in_use
from utils.project_settings import section_key
from utils.logging_utils import print_purple, print_yellow


def _days_text(first, last):
    return first.strftime("%d.%m") if first == last else f"{first.strftime('%d.%m')}-{last.strftime('%d.%m')}"


def _short_key(short):
    return "".join(str(short or "").split()).casefold()


def _warn_about_officials(officials, days):
    """Жовті підказки про таблицю "Хто ознайомлюється" за дні days (рішення
    користувача): людей немає в ОБЛІК.xlsx; штатного немає в РВЗ і замість нього
    діє ТВО (напр. КБ у відпустці - ЗКБ замість нього); сам ТВО вищої посади, а
    на своїй без заміни - виконує обов'язки обох; на посаді нікого -
    заступника в ці дні немає в шапці БР, у завданнях ЗАВДАННЯ й в аркуші
    доведення, а підрозділ лишається, лише без командира в аркуші доведення."""
    missing = officials.missing_in_oblik()
    if missing:
        names = ", ".join(f"{person.get('short')} {person.get('pib')}" for person in missing)
        print_yellow(f"Хто ознайомлюється (НАЛАШТУВАННЯ.xlsx): у ОБЛІК.xlsx немає {names} - перевірте ПІБ. Штатного, "
                     "якого немає в ОБЛІК.xlsx, вважаю відсутнім, а ТВО - на місці.")
    replaced = []
    for short, first, last, absent, acting in officials.replacements(days):
        own = officials.own_positions(acting)
        replaced.append(f"{short} {_days_text(first, last)}: {absent}; замість нього ТВО {acting.get('pib')}"
                        + (f" ({', '.join(own)})" if own else ""))
    if replaced:
        print_yellow("Штатного немає в РВЗ - замість нього діє ТВО:\n  " + "\n  ".join(replaced))
    combined = [f"{short} {_days_text(first, last)}: {person.get('pib')} - ТВО {higher}"
                for short, first, last, person, higher in officials.combinations(days)]
    if combined:
        print_yellow("ТВО вищої посади, а на його власній посаді ТВО немає - виконує обов'язки обох: посада лишається в "
                     "шапці БР і в завданнях ЗАВДАННЯ, а в аркуші доведення того, хто підписує БР, немає:\n  "
                     + "\n  ".join(combined))
    subdivisions = {_short_key(short) for short in SEQUENCE}
    vacant, commanders = [], []
    for short, first, last, why in officials.vacancies(days):
        line = f"{short} {_days_text(first, last)}: {why}" + (" (підписує штатний)" if officials.is_title(short) else "")
        (commanders if _short_key(short) in subdivisions else vacant).append(line)
    if vacant:
        print_yellow("На посаді нікого: штатного немає в РВЗ, а ТВО немає (чи він теж зайнятий) - у ці дні посади немає "
                     "в шапці БР, у завданнях ЗАВДАННЯ й в аркуші доведення. Хтось заступає - рядок тієї самої посади з "
                     "«ТВО» = Так (НАЛАШТУВАННЯ.xlsx, аркуш «Доведення»):\n  " + "\n  ".join(vacant))
    if commanders:
        print_yellow("Командира підрозділу немає в РВЗ, а ТВО немає - підрозділ у БР лишається, лише в аркуші "
                     "доведення командира немає:\n  " + "\n  ".join(commanders))


def process_generate_br(column_names_personel, rows_with_data, rows_with_tvo_data, city, coordinates, rows_with_pridani_sheet_data=(),
                        entry_exit=False, daily_variant=1, weekly_variant=ROTATION):
    """Документи складаються за дні з column_names_personel. У рядках rows_with_data
    є й останній день попереднього місяця (user_input.py, reference_day): з нього -
    пункт 6 щоденного витягу з ЖБД за 1-ше число і БР "вхід вихід" за цей день.
    entry_exit - чи генерувати БР "вхід вихід" (відповідь "Так" на питання в
    user_input.py); daily_variant/weekly_variant - варіанти
    абзаців ЩОДЕННА і ЗАВДАННЯ, обрані в терміналі (content/text_variants.py)."""
    create_or_clear_output_directory(OUTPUT_DIR, OUTPUT_DIR_BR, OUTPUT_DIR_BR_SAVE, OUTPUT_DIR_EXTRACT_BR, OUTPUT_DIR_COMBAT_LOG_EXTRACT_WAR)

    # Хто на посадах таблиці "Хто ознайомлюється" (штатний чи ТВО) - за статусами
    # ОБЛІК.xlsx усього особового складу (і тих, хто цього місяця пішов у СЗЧ).
    date_columns = get_date_columns(column_names_personel)
    officials = officials_for(rows_with_data, date_columns)
    _warn_about_officials(officials, [column for column in date_columns
                                      if column.month == int(MONTH) and column.year == int(YEAR)])

    # Аркуш "ПРИДАНІ" У САМОМУ ОБЛІК.xlsx (constants.PRIDANI_SHEET_NAME) - той
    # самий формат рядків, що й звичайний особовий склад (ПІДРОЗДІЛ/ПОСАДА/
    # ЗВАННЯ/ПІБ + дні з тими ж значеннями 30/70/100/170 тощо, ключовані ТИМИ Ж
    # datetime, що й column_names_personel) - тож просто ДОДАЄМО ці рядки до
    # rows_with_data ще ДО решти обробки: приданий особовий склад отримує БР/
    # витяги з ЖБД за свої дні 100/70/170 через ТУ САМУ логіку категоризації
    # (content/br_general_catalog.py), без жодних змін там. НЕ потрапляє в
    # рапорт на додаткову винагороду - money-звіти НЕ отримують ці рядки
    # взагалі (окремий, не об'єднаний список у GeneratorInputs/user_input.py) -
    # підтверджено користувачем.
    rows_with_data = [*rows_with_data, *rows_with_pridani_sheet_data]

    # В/сл, хто пішов у СЗЧ ПРОТЯГОМ поточного місяця - не потрапляє в БР
    # документи взагалі (раніше прибиралось ще в user_input.py, СПІЛЬНОЮ
    # точкою для БР і рапорту на додаткову винагороду - тепер рапорт застосовує
    # ІНШЕ правило, див. _blank_non_szch_days_for_szch_started_this_month у
    # generate_report_for_get_money.py, тож фільтрація рознесена по викликачах).
    all_rows_with_data = rows_with_data
    rows_with_data = _exclude_by_szch_started_this_month(rows_with_data, date_columns)

    # ОБЛІК.xlsx більше не містить колонки СТАТУС - див. пояснення в
    # generate_report_for_get_money.process_generate_report_for_get_money.
    status_lookup = {}

    # Заступник без жодного рядка в таблиці - його просто немає в БР (рішення
    # користувача); підрозділ без командира лишається - підказка.
    missing = missing_recipients(SEQUENCE, officials)
    if missing:
        print_yellow("Аркуш доведення: у таблиці «Хто ознайомлюється» (аркуш «Доведення» НАЛАШТУВАННЯ.xlsx) немає "
                     f"командира {', '.join(missing)} - в аркуші доведення БР його не буде.")

    # Шапки, завдання й аркуші доведення всіх БР беруть, хто на посадах, з officials;
    # абзаци ЩОДЕННА й завдання ЗАВДАННЯ - обраних варіантів.
    with officials_for_run(officials), text_variants_in_use(daily_variant, weekly_variant):
        fallbacks = daily_fallbacks()
        if fallbacks:
            names = {section_key(name): name for name in SEQUENCE}
            print_yellow(f"ЩОДЕННА, варіант {daily_variant}: немає абзацу для "
                         f"{', '.join(names.get(key, key) for key in fallbacks)} - узято абзац "
                         "варіанта 1 (НАЛАШТУВАННЯ.xlsx, таблиця «Тексти підрозділів»).")
        entry_exit_documents = None
        if entry_exit:
            # Ті самі рядки, що й для щоденних БР (з приданими, без СЗЧ цього
            # місяця); завдання - з БЧС за день входу, а для підрозділів без БЧС -
            # з колонки завдань ОБЛІК.xlsx (default_task_for).
            entry_exit_documents = EntryExitDocuments(rows_with_data, column_names_personel, rows_with_tvo_data,
                                                      city, coordinates, default_task_for())
            days = [col_name for col_name in column_names_personel if isinstance(col_name, datetime)]
            if days:
                entry_exit_documents.generate_before(min(days))

        # Документи кожного дня - у такому порядку (так їх видно й у терміналі,
        # рішення користувача): ЗАВДАННЯ і витяг з ЖБД до нього, ЩОДЕННА і витяг з
        # ЖБД, "вхід вихід" і витяг з ЖБД, застосування безпеки. Витяг з БР
        # (output/extractbr) створюється разом зі своїм БР.
        for col_name in column_names_personel:
            if isinstance(col_name, datetime):
                higher_commander_data = find_higher_commander(rows_with_tvo_data, rows_with_data, HIGHER_COMMANDER_TITLE, col_name)
                commander_data = find_higher_commander(rows_with_tvo_data, rows_with_data, COMMANDER_TITLE, col_name)

                # "ЗАВДАННЯ" (generate_documents_br) і не-щоденний "Витяг з ЖБД"
                # (generate_documents_combat_log_extract_war_every_week) генеруються для дат із
                # ФАКТИЧНИМ БР бат (NUMBER_OF_DOCUMENTS_BRS_EVERY_WEEK, поле 'бат' непусте; витяг -
                # ще й на останній день періоду без нового БР, див. elif нижче) - а не за
                # умовною сіткою "1-ше число чи кожні 7 днів": реальні БР видаються
                # нерівномірно, тож генерація завжди прив'язана до того, коли БР дійсно
                # видано (period_text/variant у самих генераторах рахується так само -
                # див. get_bat_period_and_variant).
                in_selected_month = col_name.month == int(MONTH) and col_name.year == int(YEAR)
                if in_selected_month and NUMBER_OF_DOCUMENTS_BRS_EVERY_WEEK.get(date_to_str(col_name), {}).get('бат'):
                    generate_documents_br(Document(), col_name, higher_commander_data, city, coordinates, OUTPUT_DIR_BR)
                    generate_documents_br(Document(), col_name, higher_commander_data, city, coordinates, OUTPUT_DIR_EXTRACT_BR, is_extract_br=True)
                    generate_documents_combat_log_extract_war_every_week(Document(), col_name, commander_data)
                elif in_selected_month and get_bat_order_ending_on(date_to_str(col_name), NUMBER_OF_DOCUMENTS_BRS_EVERY_WEEK):
                    # Нового БР бат цього дня немає, але на нього закінчується період
                    # останнього БР місяця (БР від 28.11 - з 29.11 по 30.11): звіт про
                    # його виконання (пункт 6) датується цим днем - окремий щотижневий
                    # витяг лише з пунктом 6.
                    generate_documents_combat_log_extract_war_every_week(Document(), col_name, commander_data)

                date = pd.to_datetime(col_name, errors='coerce')
                if pd.notna(date) and date_to_str(date) in NUMBER_OF_DOCUMENTS_BRS_EVERY_DAY: # type: ignore
                    section_lists = generate_content_br_general(rows_with_data, col_name, higher_commander_data, status_lookup)
                    generate_documents_br_general(Document(), col_name, rows_with_data, section_lists, higher_commander_data, city, coordinates)
                    generate_documents_br_general(Document(), col_name, rows_with_data, section_lists, higher_commander_data, city, coordinates, commander_data, is_extract_br=True)
                    # Пункт 6 витягу - хто виконував учорашнє БР. За 1-ше число це БР
                    # минулого місяця: той, хто пішов у СЗЧ уже цього місяця, у ньому ще був.
                    previous_date = col_name - pd.DateOffset(days=1)
                    previous_rows = rows_with_data if previous_date.month == col_name.month else all_rows_with_data
                    previous_section_lists = generate_content_br_general(previous_rows, previous_date, higher_commander_data, status_lookup)
                    generate_extract_log_war_general_br_every_day(Document(), col_name, commander_data, section_lists, previous_section_lists, city, coordinates)

                if entry_exit_documents is not None:
                    entry_exit_documents.generate_day(col_name)

                generate_documents_br_save(Document(), col_name, higher_commander_data, city, coordinates, OUTPUT_DIR_BR_SAVE)

        if entry_exit_documents is not None:
            entry_exit_documents.finish()

    # Звірка витягів з ЖБД із самими ЖБД - подвійним кліком у теці витягів
    # (checker_log_war): питає теку ЖБД і пише звіт Word про різницю.
    if write_launcher(OUTPUT_DIR_COMBAT_LOG_EXTRACT_WAR):
        print_purple(f"Звірити витяги з ЖБД із самими ЖБД: «{LAUNCHER_NAME}» у папці {OUTPUT_DIR_COMBAT_LOG_EXTRACT_WAR}.")

    return True
