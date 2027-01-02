from constants import SECTION_LISTS, SHORT_UNIT_BATTALION, SHORT_UNIT_BRIGADE, MONEY_REPORT_CATEGORIES
from content.br_flags import always_in_br
from content.entry_exit import combat_key
from content.money_report_helpers import _is_not_paid_value, normalize_name, resolve_status_category


def _enemy_territory_categories():
    """Назви категорій "дії на території противника" - такі особи не отримують БР
    взагалі. Вираховується ДИНАМІЧНО з фактичного constants.MONEY_REPORT_CATEGORIES
    (категорії з "generate_br": False, напр. "РТГр"/"70_РТГр"/"170_РТГр" - зараз), а
    не захардкоджений список назв: видалення чи перейменування такої категорії (або
    цілого пункту) автоматично прибирає й цей виняток - людина просто отримає БР як
    усі інші, за замовчуванням ("generate_br" за відсутності ключа - True)."""
    return {
        name
        for point_categories in MONEY_REPORT_CATEGORIES.values()
        for name, config in point_categories.items()
        if name != "general" and isinstance(config, dict) and not config.get("generate_br", True)
    }


def generate_content_br_general(rows_with_data, col_name, higher_commander_data, status_lookup=None):
    for key in SECTION_LISTS:
        SECTION_LISTS[key].clear()

    enemy_territory_categories = _enemy_territory_categories()

    # Відбір/нормалізація не залежать від конкретної секції SECTION_LISTS - рахуються
    # РІВНО ОДИН раз (а не по колу для кожної секції), лише зіставлення s з k
    # відбувається нижче, окремо для кожної секції.
    eligible_rows = []
    for row in rows_with_data:
        if higher_commander_data['ПОСАДА'] == row['ПОСАДА']:
            continue
        # У БР і витягах з ЖБД - лише ті, хто цього дня на позиціях: рівно 100, 70
        # чи 170 (combat_key, те саме правило, що й у БР "вхід вихід"; рішення
        # користувача 27.12.2026). "100_ВПБП", "100_БПШП", "100_ДТЛ", "10_МЕД" - це
        # пункти виплат, а не позиції: раніше тут брались усі пункти книги, крім 30
        # і 10, і поранені та хворі потрапляли в БР. Виняток - список "Завжди в БР"
        # книги налаштувань (content/br_flags.py): ці люди - і в дні статусу
        # невиплати (напр. Задув, коли людина на позиціях).
        value = row.get(col_name, None)
        if combat_key(value) is None and not (_is_not_paid_value(value) and always_in_br(row)):
            continue

        # Ті, хто виконує дії на території противника (категорії з
        # "generate_br": False в MONEY_REPORT_CATEGORIES), не отримують
        # БР - для них БР взагалі не генерується.
        if status_lookup is not None:
            status_raw = status_lookup.get(normalize_name(row.get('ПІБ', '')))
            if resolve_status_category(status_raw, row.get('ПІДРОЗДІЛ')) in enemy_territory_categories:
                continue

        unit = row.get('ПІДРОЗДІЛ', '')
        s = unit.replace(' ', '').lower() if isinstance(unit, str) else unit
        eligible_rows.append((s, row))

    for k, val in SECTION_LISTS.items():
        for s, row in eligible_rows:
            if (s in k if isinstance(k, (tuple, list)) else s == k):
                val.append(row)

    return get_unique_sections_list(SECTION_LISTS)


def get_unique_sections_list(section_list):
    unique_section_list = {}
    for section, rows in section_list.items():
        unique_rows = []
        seen_records = set()

        for row in rows:
            record_id = (row.get('ПІБ'), row.get('ЗВАННЯ'))

            if record_id not in seen_records:
                seen_records.add(record_id)
                unique_rows.append(row)

        unique_section_list[section] = unique_rows
    return unique_section_list


def get_content_log_general_extract_log_war(section_lists, paragraph_map, city, coordinates):
    catalog = []

    for section, data in section_lists.items():
        if not data:
            continue

        section_key = ", ".join(section) if isinstance(section, (list, tuple)) else section
        template = paragraph_map.get(section_key, "")

        if not template:
            continue

        params = {
            "city": city,
            "coordinates": coordinates,
            "battalion": SHORT_UNIT_BATTALION,
            "unit": f"{SHORT_UNIT_BATTALION} {SHORT_UNIT_BRIGADE}"
        }
        text = template.format(**params)

        personnel = ", ".join([f"{row.get('ЗВАННЯ', '')} {row.get('ПІБ', '')}".strip() for row in data])

        catalog.append(f"{text} {personnel};")

    return "\n".join(catalog)


def get_catalog_log_general_extract_log_war(section_lists, store, city, coordinates):
    for section, data in section_lists.items():
        key = ", ".join(section) if isinstance(section, (list, tuple)) else section
        parts = [f"{row.get('ЗВАННЯ', '')} {row.get('ПІБ', '')}".strip() for row in data if row.get('ПІБ')]
        if not parts: store.pop(key, None); continue
        content = "; ".join(parts) + ";"
        params = {
            "city": city,
            "coordinates": coordinates,
            "battalion": SHORT_UNIT_BATTALION,
            "unit": f'{SHORT_UNIT_BATTALION} {SHORT_UNIT_BRIGADE}'
        }

        header = store[key].format(**params)
        store[key] = f"{header} {content}"

    return "\n".join(map(str, store.values())).replace("  ", " ").strip()
