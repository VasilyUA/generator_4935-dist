"""Витяг з ЖБД до БР "вхід вихід" - окремий файл "Витяг з ЖБД для БР - №N дд.мм.рррр
вхід вихід.docx" (рішення користувача) на кожен день X, коли:
- видано БР "вхід вихід" (пункти 4 і 5 - те саме бойове завдання бригади й ті
  самі абзаци, що й у БР);
- і/або виконувалось учорашнє БР "вхід вихід" (пункт 6, датований X: хто куди
  перемістився - у минулому часі).
Лише пункт 6 (нового БР цього дня немає) - у назві файлу номер учорашнього БР,
як і в щотижневого витягу за останній день періоду. Тексти - з таблиці "Тексти
вхід/вихід" книги налаштувань."""
from formatting.docx_utils import add_combat_log_extract_table, save_combat_log_extract_war, setup_combat_log_extract_document
from content.entry_exit import fill

# Так само, як і в назві самого БР ("№N вхід вихід дд.мм.рррр.docx").
ENTRY_EXIT_LOG_FILE_SUFFIX = " вхід вихід"


def entry_exit_log_text(texts, today=None, previous=None):
    """Текст клітинки витягу з ЖБД. today - {"values": написи, "paragraphs": [абзац БР]}
    БР "вхід вихід" цього дня чи None; previous - {"values": написи пункту 6,
    "lines": [рядок]} учорашнього БР чи None."""
    parts = ["..."]
    if today is not None:
        values = today["values"]
        parts += [
            fill(texts["EE_LOG_POINT_4_HEADING"], values),
            fill(texts["EE_LOG_POINT_4_TEXT"], values),
            "...",
            fill(texts["EE_LOG_POINT_5_HEADING"], values),
            "...",
            fill(texts["EE_LOG_POINT_5_INTRO"], values),
            *today["paragraphs"],
            "...",
        ]
    parts += [fill(texts["EE_LOG_POINT_6_HEADING"], {}), "..."]
    if previous is not None:
        parts += [fill(texts["EE_LOG_POINT_6_INTRO"], previous["values"]), *previous["lines"], "..."]
    return "\n".join(parts)


def generate_extract_log_war_entry_exit(doc, safe_col_name, commander_data, texts, number, today=None, previous=None):
    """Витяг з ЖБД за safe_col_name ("дд.мм.рррр"); number - номер у назві файлу
    (БР цього дня, а без нього - учорашнього); None - назва без "№N "."""
    setup_combat_log_extract_document(doc, safe_col_name)
    add_combat_log_extract_table(doc, safe_col_name, entry_exit_log_text(texts, today, previous))
    # number_objects - лише для number=None: тоді номера в назві немає (а не номер щотижневого БР).
    save_combat_log_extract_war(doc, safe_col_name, commander_data, number_objects={safe_col_name: {"бат": None}},
                                file_suffix=ENTRY_EXIT_LOG_FILE_SUFFIX, number=number)
