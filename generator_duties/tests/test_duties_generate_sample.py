import importlib.util
import os
from pathlib import Path

from content.roster_reader import read_roster
from content.sources import load_sources
from utils.settings_book import read_settings


def _load_module():
    path = Path(__file__).resolve().parent.parent / "resources_example" / "generate_sample.py"
    spec = importlib.util.spec_from_file_location("duties_generate_sample", path)
    assert spec is not None and spec.loader is not None
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


def test_generate_sample_creates_readable_resources_once(tmp_path, monkeypatch, capsys):
    module = _load_module()
    target = tmp_path / "resources"
    monkeypatch.setattr(module, "RESOURCES_DIR", str(target))
    module.main()
    assert sorted(os.listdir(target)) == ["Зразки приклад.docx", "НАЛАШТУВАННЯ.xlsx", "Статут приклад.htm",
                                          "Штат приклад.xlsx"]
    data, _, outdated = read_settings(str(target / "НАЛАШТУВАННЯ.xlsx"))
    assert not outdated
    assert data["unit"]["MILITARY_UNIT"] == "Військова частина A0000"
    assert data["lantern"]["copy_1"] == "Прим. № 1: 0 бат" and data["lantern"]["copy_2"] == ""
    assert len(read_roster(str(target), data["roster"]).slots) == 6
    sources = load_sources(str(target))
    assert sources.statute and sources.extract and sources.sample and sources.sample.blocks
    module.main()
    assert "вже існує" in capsys.readouterr().out
