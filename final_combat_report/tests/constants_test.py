import os
import sys
from pathlib import Path

sys.path.append(str(Path(__file__).resolve().parent.parent))

import constants as m


# -------------------------
# Книга налаштувань - аркуші «Позивні» і «Синоніми БК» → словники з ключем
# (екіпаж, позивний/запис витрати) нижнім регістром
# -------------------------
def test_ambiguous_callsign_overrides_loaded_from_settings_book():
    assert isinstance(m.AMBIGUOUS_CALLSIGN_OVERRIDES, dict)
    assert all(isinstance(k, tuple) and len(k) == 2 for k in m.AMBIGUOUS_CALLSIGN_OVERRIDES)
    assert all(part == part.lower() for k in m.AMBIGUOUS_CALLSIGN_OVERRIDES for part in k)


def test_bk_synonym_crew_overrides_loaded_from_settings_book():
    assert isinstance(m.BK_SYNONYM_CREW_OVERRIDES, dict)
    assert all(isinstance(k, tuple) and len(k) == 2 for k in m.BK_SYNONYM_CREW_OVERRIDES)


# -------------------------
# Назви підрозділів - лише з книги: похідні значення будуються з них
# -------------------------
def test_unit_lists_built_from_settings():
    assert m.UNITS[0] == m.UNIT_COMPANY_ONE and m.UNITS[-1] == m.UNIT_COMPANY_INFIRMARY
    assert m.TABLE_5_1_ROWS[0] == m.UNIT_COMPANY_ONE.replace(" ", "")
    assert m.UNIT_BRIGADE_SPELLINGS[0] == m.UNIT_BRIGADE


def test_bk_file_and_uav_label_have_values():
    assert os.path.basename(m.BK_UAV_FILE_PATH).endswith(".xlsx")
    assert m.UAV_REPORT_LABEL


def test_report_file_name_uses_battalion_from_settings():
    assert m.REPORT_FILE_NAME_TEMPLATE.format(date="01.01.2026") == f"Додаток №1 ПБД_{m.UNIT_BATTALION} 01.01.2026.docx"
