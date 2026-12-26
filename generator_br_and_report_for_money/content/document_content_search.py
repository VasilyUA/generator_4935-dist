import os
import re
import zipfile

from docx import Document

from constants import SHORT_UNIT_BATTALION, SHORT_UNIT_BRIGADE
from content.doc_text import doc_text, is_old_doc
from content.money_report_helpers import normalize_name
from utils.date_utils import to_date
from utils.logging_utils import print_yellow
from utils.word_app import shared_word

# "№79 ЗАВДАННЯ 05.06.2026.docx"/"№27 ЩОДЕННА 01.06.2026.doc" - номер, тип
# (ЩОДЕННА/ЗАВДАННЯ), дата, розширення (.docx чи ЛЕГАСІ-бінарний .doc - на відміну
# від sync/constants_sync.py, тут .doc теж підтримується, бо файли реально
# трапляються в обох форматах - extract_document_text читає обидва).
_DAILY_OR_TASK_FILENAME_RE = re.compile(r"№(\d+)\s*(ЩОДЕННА|ЗАВДАННЯ)\s+(\d{2}\.\d{2}\.\d{4})\.(docx|doc)$", re.IGNORECASE)


_WINDOWS_PATH_RE = re.compile(r"[A-Za-z]:[\\/][^'\"]*?([^\\/'\"]+)(?=['\"]|$)")


def describe_read_error(error):
    """Чому файл не прочитано - коротко, для людини (без шляхів тимчасових тек і
    технічних подробиць): пошкоджений файл, архів з паролем, відповідь Word."""
    text = str(error)
    lowered = text.lower()
    if "encrypted" in lowered or "password" in lowered:
        return "архів захищено паролем"
    excepinfo = getattr(error, "excepinfo", None)  # pywintypes.com_error - помилка Word
    if excepinfo and len(excepinfo) > 2 and excepinfo[2]:
        return f"Word пише: «{excepinfo[2].splitlines()[0].strip()}»"
    if isinstance(error, (zipfile.BadZipFile, zipfile.LargeZipFile)) or "crc" in lowered or "bad magic" in lowered:
        return "файл пошкоджений"
    if "package not found" in lowered or "no item named" in lowered or "not a zip file" in lowered:
        return "це не документ Word (.docx) або файл пошкоджений"
    first_line = text.splitlines()[0].strip() if text.strip() else type(error).__name__
    return _WINDOWS_PATH_RE.sub(lambda match: match.group(1), first_line)[:200]


def _report_error(message, errors):
    """errors=None (типовий виклик - найчастіше поза контекстом прогрес-бару) -
    одразу друкує жовтим. errors=список (sync.constants_sync.
    sync_brigade_document_numbers_from_folder - сканування ЙДЕ під print_progress) -
    лише додає туди, нічого не друкуючи тут: виклик може трапитись ПОСЕРЕД
    активного рядка "лоудингу", і негайний друк "приклеївся" б до кінця
    смужки прогресу в тому самому рядку консолі - викликач сам друкує
    зібрані errors ОДНИМ акуратним блоком, коли сканування вже завершене."""
    if errors is None:
        print_yellow(message)
    else:
        errors.append(message)


def _docx_text(file_path):
    doc = Document(file_path)
    paragraphs_text = "\n".join(p.text for p in doc.paragraphs)
    tables_text = "\n".join(cell.text for table in doc.tables for row in table.rows for cell in row.cells)
    return f"{paragraphs_text}\n{tables_text}"


def _doc_text_without_word(file_path):
    """Текст .doc напряму з файлу - у сотні разів швидше, ніж через Word; None -
    файл прочитає лише Word (пароль, незвичний формат). Що це за формат
    насправді - за вмістом: під назвою .doc буває і .docx."""
    try:
        with open(file_path, "rb") as file:
            data = file.read()
        return doc_text(data) if is_old_doc(data) else _docx_text(file_path)
    except Exception:
        return None


def extract_document_text(file_path, errors=None, display_name=None):
    """Текст .docx (python-docx, абзаци+таблиці) чи .doc (content/doc_text.py, а
    чого він не вміє - через сам Word, Word COM). Будь-яка помилка (немає
    pywin32, Word не встановлено/не відкрився, файл пошкоджено) - попередження
    (errors, _report_error) і порожній рядок, а не падіння: пошук по решті
    файлів триває. display_name - як назвати файл у попередженні (напр. з
    назвою архіву, з якого його розпаковано); за замовчуванням - назва файлу
    без шляху."""
    name = display_name or f"«{os.path.basename(file_path)}»"
    ext = os.path.splitext(file_path)[1].lower()
    if ext == ".docx":
        try:
            return _docx_text(file_path)
        except Exception as error:
            _report_error(f"Не вдалось прочитати {name}: {describe_read_error(error)}", errors)
            return ""
    if ext == ".doc":
        text = _doc_text_without_word(file_path)
        return extract_document_text_via_word_com(file_path, errors, name) if text is None else text
    return ""


def extract_document_text_via_word_com(file_path, errors=None, display_name=None):
    name = display_name or f"«{os.path.basename(file_path)}»"
    try:
        import pythoncom  # noqa: F401
        import win32com.client  # noqa: F401
    except ImportError:
        _report_error(f"Не вдалось прочитати {name}: pywin32 недоступний, а .doc читається лише через Word.", errors)
        return ""

    with shared_word() as get_word:
        try:
            word = get_word()
            try:
                document = word.Documents.Open(os.path.abspath(file_path), ReadOnly=True)
            except Exception as error:
                _report_error(f"Не вдалось відкрити {name} у Word: {describe_read_error(error)}", errors)
                return ""
            try:
                return document.Content.Text
            finally:
                document.Close(SaveChanges=False)
                document = None  # звільнити, доки Word ще працює (utils/word_app.py)
        except Exception as error:
            _report_error(f"Не вдалось прочитати {name}: {describe_read_error(error)}", errors)
            return ""


def _scan_daily_or_task_files(folder, scope):
    """Спільне сканування ЩОДЕННА/ЗАВДАННЯ файлів folder (рекурсивно, os.walk, за
    іменем у межах директорії) - спільна основа для find_person_document_references
    (підстави за ПІБ) і collect_missing_document_coverage_warnings (перевірка покриття по датах):
    для КОЖНОГО файлу, чий текст вдалось прочитати, повертає (дата документа - date,
    тип документа - "ЩОДЕННА" чи "ЗАВДАННЯ", готовий рядок підстави, НОРМАЛІЗОВАНИЙ -
    через .upper() - текст файлу).

    scope="only_task" - пропускає файли ЩОДЕННА, лишає лише ЗАВДАННЯ (менша,
    швидша вибірка); будь-яке інше значення (зокрема "all") - обидва типи."""
    for dirpath, _dirnames, filenames in os.walk(folder):
        for filename in sorted(filenames):
            match = _DAILY_OR_TASK_FILENAME_RE.search(filename)
            if not match:
                continue
            number, doc_type, date_str, _ext = match.groups()
            doc_type = doc_type.upper()
            if scope == "only_task" and doc_type != "ЗАВДАННЯ":
                continue

            text = extract_document_text(os.path.join(dirpath, filename))
            if not text:
                continue
            normalized_text = " ".join(text.split()).upper()

            line = f"БР {SHORT_UNIT_BATTALION} {SHORT_UNIT_BRIGADE} №{number} від {date_str}"
            yield to_date(date_str), doc_type, line, normalized_text


@shared_word()
def find_person_document_references(folder, roster_names, scope):
    """Шукає ПОВНЕ ПІБ (roster_names - вже normalize_name'ені) у тексті КОЖНОГО
    файлу ЩОДЕННА/ЗАВДАННЯ в folder - на відміну від
    sync.constants_sync.sync_document_numbers_from_folder (один номер на ДАТУ,
    застосовується до всіх однаково), тут номер того самого документа
    підставляється ЛИШЕ тим, чиє ПІБ дійсно згадане в його тексті.

    Повертає {normalized_pib: [(date, doc_type, рядок), ...]} - лише для людей,
    кого дійсно знайдено хоча б в одному файлі; порядок - за порядком сканування
    файлів (_scan_daily_or_task_files). Дата й тип документа лишаються в
    результаті (а не відкидаються одразу) - РЕГРЕСІЯ (реальний випадок,
    підтверджено користувачем): людина, чиє ПІБ трапляється в тексті файлу
    ЩОДЕННА практично кожного дня (напр. постійний запис на кшталт списку
    складу зв'язку), отримувала в "Підстава для виплати" ОДНОГО нового дня
    (напр. "Додаток 1 доповнити" - лише 15.09) рядки БР за ввесь місяць одразу -
    викликач (content.report_changes._delta_rows_for_point) фільтрує ЩОДЕННА-
    рядки за конкретними display_dates ЦЬОГО рядка (ЗАВДАННЯ - НЕ фільтрує:
    один такий документ свідомо описує НАПЕРЕД цілий період, а не один
    конкретний день - підтверджено наявними тестами з ЗАВДАННЯ-документом,
    чия дата НЕ збігається з днем участі)."""
    results = {}
    for date, doc_type, line, normalized_text in _scan_daily_or_task_files(folder, scope):
        for name in roster_names:
            if name and name in normalized_text:
                results.setdefault(name, []).append((date, doc_type, line))
    return results


def _format_display_pib(pib):
    """"Прізвище Ім'я По батькові" для читабельного показу в повідомленнях -
    перше слово (прізвище) ВЕЛИКИМИ літерами, решта слів (ім'я, по батькові) -
    лише перша літера велика, решта маленькі - підтверджено користувачем.
    Регістр самого аргументу не важливий (працює однаково і з normalize_name'еним
    "ПЕРШИЙ ПЕРШИЙ ПЕРШИЙ", і зі звичайним "Перший Перший Перший") - результат
    завжди нормалізується до цього єдиного вигляду."""
    words = pib.split()
    if not words:
        return pib
    surname, *rest = words
    return " ".join([surname.upper()] + [word[:1].upper() + word[1:].lower() for word in rest])


@shared_word()
def collect_missing_document_coverage_warnings(folder, person_dates, scope, rank_by_pib=None, subdivision_by_pib=None):
    """Для КОЖНОЇ дати з person_dates[normalized_pib] (дні фактичної участі людини
    в пункті 100 - єдиному, для якого застосовується, підтверджено користувачем,
    лише для рапорту на поправки в наказі за попередні місяці) - перевіряє, чи є
    ХОЧ ОДИН файл ЩОДЕННА/ЗАВДАННЯ, датований САМЕ цим днем (за назвою файлу), чий
    текст дійсно згадує ПІБ цієї людини.

    Повертає список готових рядків попередження (не друкує їх сама, на відміну
    від старої версії) - підтверджено користувачем: ці попередження мають
    потрапити в САМ WORD-документ (окремий список у кінці), а не в термінал -
    викликач (content.report_changes) збирає їх і передає далі в рендер
    (generators.generate_report_for_get_money._add_missing_coverage_section).

    ПІБ у самому тексті попередження - ЗАВЖДИ у вигляді "ПРІЗВИЩЕ Ім'я По
    батькові" (_format_display_pib), незалежно від регістру ключа person_dates.
    rank_by_pib/subdivision_by_pib - опційно, {normalized_pib: ЗВАННЯ/ПІДРОЗДІЛ} -
    додають звання й підрозділ ПЕРЕД ПІБ (у порядку "підрозділ звання ПІБ", як у
    колонках звичайної таблиці рапорту - ПІДРОЗДІЛ, ПОСАДА, ЗВАННЯ, ПІБ), кожен -
    лише якщо передано і непорожнє для цієї людини - підтверджено користувачем.

    person_dates - {normalized_pib: [дата, ...]} (date чи datetime - порівнюється
    лише за .date() через to_date). find_person_document_references (вище)
    окремо й незалежно будує самі рядки підстави."""
    covered_dates_by_pib = {}
    for date, _doc_type, _line, normalized_text in _scan_daily_or_task_files(folder, scope):
        for pib in person_dates:
            if pib and pib in normalized_text:
                covered_dates_by_pib.setdefault(pib, set()).add(date)

    warnings = []
    for pib, dates in person_dates.items():
        covered = covered_dates_by_pib.get(pib, set())
        subdivision = (subdivision_by_pib or {}).get(pib, "")
        rank = (rank_by_pib or {}).get(pib, "")
        name_parts = [part for part in (subdivision, rank, _format_display_pib(pib)) if part]
        display_name = " ".join(name_parts)
        for raw_date in sorted(dates):
            date = to_date(raw_date)
            if date not in covered:
                warnings.append(
                    f"Немає документа (ЩОДЕННА/ЗАВДАННЯ) за {date.strftime('%d.%m.%Y')} "
                    f"для {display_name} - підстава на цей день відсутня."
                )
    return warnings
