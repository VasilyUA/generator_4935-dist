import calendar
from datetime import datetime, timedelta

from dateutil.relativedelta import relativedelta


def year_of_month(month, today):
    """Рік обраного місяця (month - "01".."12"): найпізніший такий місяць не далі
    ніж наступний за сьогоднішнім. У січні 2027 "12" - грудень 2026 (минулий),
    "01" - січень 2027, "02" - лютий 2027 (наперед), "03" - березень 2026."""
    latest = today + relativedelta(months=1)
    return latest.year if int(month) <= latest.month else latest.year - 1


def to_date(x):
    if isinstance(x, datetime):
        return x.date()
    elif isinstance(x, str):
        # .strip() - constants.py (MONEY_REPORT_GENERAL_REFERENCES_LOG_WAR тощо) редагується
        # вручну, і зайвий пробіл на кінці дати (напр. "08.08.2026 ") - реальна помилка, яку
        # strptime інакше сприймає як "невідомий формат" замість очевидного typo.
        for fmt in ("%Y-%m-%d", "%d.%m.%Y"):
            try:
                return datetime.strptime(x.strip(), fmt).date()
            except ValueError:
                continue
    raise ValueError(f"Невідомий формат або тип дати: {x!r}")


def date_to_str(date_str, action='-', days=0):
    delta = timedelta(days if action == '+' else -days)
    return (to_date(date_str) + delta).strftime('%d.%m.%Y')


def last_day_of_previous_month(month, year):
    """Останній день місяця перед обраним (month, year - як constants.MONTH/YEAR):
    для грудня 2026 - 30.11.2026."""
    return datetime(int(year), int(month), 1) - timedelta(days=1)


def get_bat_period_and_variant(col_name, number_of_documents_brs, num_variants=3):
    """Ділить місяць на періоди за ФАКТИЧНИМИ датами БР бат (constants.NUMBER_OF_DOCUMENTS_BRS_EVERY_WEEK,
    записи з непустим полем 'бат') - а не за фіксованою 7-денною сіткою від 1-го числа:
    реальні БР видаються нерівномірно (напр. 01, 07, 14, 21, 27 числа - остання пара лише
    6 днів, а не 7), тож розпорядження "ЗАВДАННЯ" має описувати період до ФАКТИЧНОЇ дати
    наступного БР бат, а не до умовної межі тижня.

    col_name - дата розпорядження, що генерується; ОЧІКУЄТЬСЯ, що для неї в
    number_of_documents_brs є запис із непустим 'бат' (викликач сам перевіряє цю умову
    перед викликом - генерація "ЗАВДАННЯ" відбувається лише для таких дат).

    Розпорядження від 1-го числа описує період, що починається того ж дня;
    розпорядження, видане не 1-го числа, описує НАСТУПНИЙ період (від наступного дня) -
    так само, як і раніше (get_weekly_period_and_variant). Період закінчується датою
    НАСТУПНОГО (хронологічно за col_name) непустого 'бат' цього ж місяця - або останнім
    днем місяця, якщо col_name - останній непустий 'бат' місяця.

    Індекс варіанту - порядковий номер col_name серед УСІХ непустих 'бат' цього місяця
    (0-відлік, за колом від 0 до num_variants-1), а НЕ номер тижня - тож ротація завжди
    йде рівно по одному варіанту на кожне фактичне розпорядження, незалежно від того,
    скільки днів між ними насправді."""
    start_date, end_date, variant_index = _bat_period(col_name, number_of_documents_brs, num_variants)
    period_text = f"з {start_date.strftime('%d.%m.%Y')} по {end_date.strftime('%d.%m.%Y')}"
    return period_text, variant_index


def _bat_period(col_name, number_of_documents_brs, num_variants=3):
    """(перший день, останній день, індекс варіанту) періоду БР бат від col_name -
    правила див. get_bat_period_and_variant."""
    date = to_date(col_name)
    bat_dates = sorted(
        to_date(date_str) for date_str, entry in number_of_documents_brs.items()
        if entry.get('бат') and to_date(date_str).year == date.year and to_date(date_str).month == date.month
    )
    index = bat_dates.index(date)
    variant_index = index % num_variants

    start_date = date if date.day == 1 else date + timedelta(days=1)
    if index + 1 < len(bat_dates):
        end_date = bat_dates[index + 1]
    else:
        last_day_of_month = calendar.monthrange(date.year, date.month)[1]
        end_date = date.replace(day=last_day_of_month)
    return start_date, end_date, variant_index


def get_prev_general(date_str, d):
    """Повертає ключ (дата-рядок) із НАЙПІЗНІШОЮ датою серед d, що СТРОГО РАНІШЕ за
    date_str І має непорожній 'бат' - тобто дійсно РЕАЛЬНЕ попереднє щоденне
    розпорядження, а не сам date_str (навіть якщо він теж є ключем d - як завжди
    буде для реального виклику, generate_extract_log_war_general_br_every_day.py
    передає СЬОГОДНІШНЮ дату, для якої в d вже є власний запис) і не "заглушка"
    сітки дат із порожнім 'бат' (напр. кінець попереднього місяця до першого
    реального щоденного розпорядження - на таку дату посилатись у звіті про
    виконання не можна, там немає жодного номера). None - якщо date_str не
    парситься, чи в d взагалі немає жодного запису, що відповідає обом умовам
    (напр. це найперший день, за який дійсно ведеться облік)."""
    try:
        t = datetime.strptime(date_str.strip(), "%d.%m.%Y")
    except Exception:
        return None

    earlier = [
        (k, datetime.strptime(k, "%d.%m.%Y"))
        for k, v in d.items()
        if v.get('бат') and datetime.strptime(k, "%d.%m.%Y") < t
    ]
    if not earlier:
        return None
    return max(earlier, key=lambda item: item[1])[0]


def get_bat_order_ending_on(date_str, number_of_documents_brs):
    """Ключ (дата-рядок) тижневого БР бат, чий період (get_bat_period_and_variant)
    закінчується САМЕ date_str, - про його виконання звітує пункт 6 витягу з ЖБД
    за date_str, і датується звіт саме цим днем. Посеред місяця це попередній БР:
    період БР від 01.07 - з 01.07 по 07.07, звіт про нього - у витягу за 07.07
    (разом із новим БР того ж дня). Період останнього БР місяця закінчується
    останнім днем місяця: БР від 28.10 - з 29.10 по 31.10, звіт - у витягу за
    31.10, а НЕ за 01.11 (БР від 01.11 починає новий період того ж дня, тож
    пункт 6 його витягу порожній). None - якщо на date_str не закінчується
    жоден період (чи дата не парситься)."""
    order_date = get_prev_general(date_str, number_of_documents_brs)
    if order_date is None:
        return None
    _start_date, end_date, _variant_index = _bat_period(order_date, number_of_documents_brs)
    return order_date if end_date == to_date(date_str) else None
