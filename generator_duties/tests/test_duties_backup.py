import os
from datetime import date

import pytest

from utils.backup import backup_root, dated_folder, list_versions, next_version, save_version


def _sources(tmp_path):
    resources = tmp_path / "resources"
    resources.mkdir()
    (resources / "штат.xlsx").write_text("штат", encoding="utf-8")
    (resources / "~$штат.xlsx").write_text("lock", encoding="utf-8")
    output = tmp_path / "output"
    output.mkdir()
    (output / "книга.docx").write_text("1", encoding="utf-8")
    (output / "~$книга.docx").write_text("lock", encoding="utf-8")
    return resources, output


def test_dated_folder_is_named_by_day(tmp_path):
    assert dated_folder(str(tmp_path), date(2026, 12, 9)) == str(tmp_path / "Обов'язки_09.12.2026")


@pytest.mark.parametrize("chosen", [
    "D:/архів",
    "D:/архів/Обов'язки_09.12.2026",
    "D:/архів/Обов’язки_08.12.2026",
    "D:/архів/Обов'язки_09.12.2026/v2",
])
def test_backup_root_steps_out_of_day_and_version_folders(chosen):
    assert backup_root(chosen) == os.path.normpath("D:/архів")


def test_backup_root_keeps_other_folders():
    assert backup_root("D:/архів/v2") == os.path.normpath("D:/архів/v2")
    assert backup_root("D:/архів/Обов'язки 2027") == os.path.normpath("D:/архів/Обов'язки 2027")


def test_versions_are_listed_by_number_and_next_one_follows_the_highest(tmp_path):
    dated = tmp_path / "Обов'язки_09.12.2026"
    assert list_versions(str(dated)) == [] and next_version([]) == "v1"
    for name in ("v10", "v2", "v1"):
        (dated / name).mkdir(parents=True)
    (dated / "v3.зберігаю").mkdir()
    (dated / "примітка.txt").write_text("", encoding="utf-8")
    (dated / "v4").write_text("не тека", encoding="utf-8")
    assert list_versions(str(dated)) == ["v1", "v2", "v10"]
    assert next_version(["v1", "v2", "v10"]) == "v11"


def test_save_version_copies_resources_and_output_without_office_locks(tmp_path):
    resources, output = _sources(tmp_path)
    target = tmp_path / "архів" / "Обов'язки_09.12.2026" / "v1"
    assert save_version(str(target), str(resources), str(output)) == str(target)
    assert sorted(p.name for p in target.iterdir()) == ["output", "resources"]
    assert sorted(p.name for p in (target / "resources").iterdir()) == ["штат.xlsx"]
    assert sorted(p.name for p in (target / "output").iterdir()) == ["книга.docx"]
    assert list_versions(str(target.parent)) == ["v1"]


def test_save_version_overwrites_whole_version(tmp_path):
    resources, output = _sources(tmp_path)
    target = tmp_path / "архів" / "v1"
    save_version(str(target), str(resources), str(output))
    (target / "output" / "стара книга.docx").write_text("стара", encoding="utf-8")
    (output / "книга.docx").write_text("2", encoding="utf-8")
    save_version(str(target), str(resources), str(output))
    assert sorted(p.name for p in (target / "output").iterdir()) == ["книга.docx"]
    assert (target / "output" / "книга.docx").read_text(encoding="utf-8") == "2"
    assert sorted(p.name for p in target.parent.iterdir()) == ["v1"]


def test_failed_copy_keeps_old_version(tmp_path, monkeypatch):
    resources, output = _sources(tmp_path)
    target = tmp_path / "архів" / "v1"
    save_version(str(target), str(resources), str(output))

    def broken_copy(*args, **kwargs):
        raise OSError("файл зайнятий")

    monkeypatch.setattr("utils.backup.shutil.copytree", broken_copy)
    with pytest.raises(OSError, match="зайнятий"):
        save_version(str(target), str(resources), str(output))
    assert (target / "output" / "книга.docx").read_text(encoding="utf-8") == "1"
    assert sorted(p.name for p in target.parent.iterdir()) == ["v1"]


def test_save_version_skips_missing_output(tmp_path):
    resources, _ = _sources(tmp_path)
    target = tmp_path / "архів" / "v1"
    save_version(str(target), str(resources), str(tmp_path / "немає"))
    assert sorted(p.name for p in target.iterdir()) == ["resources"]
