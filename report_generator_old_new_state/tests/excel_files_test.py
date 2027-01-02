import os

from utils.excel_files import excel_candidates, find_excel_file


def test_candidates_start_with_the_given_name_then_other_extension(tmp_path):
    path = str(tmp_path / "СПИСОК.xlsx")
    assert excel_candidates(path) == [path, str(tmp_path / "СПИСОК.xlsm")]


def test_finds_book_saved_with_the_other_extension(tmp_path):
    saved = tmp_path / "СПИСОК.xlsm"
    saved.write_bytes(b"")
    assert find_excel_file(str(tmp_path / "СПИСОК.xlsx")) == str(saved)


def test_prefers_the_given_name_when_both_exist(tmp_path):
    for extension in (".xlsx", ".xlsm"):
        (tmp_path / f"СПИСОК{extension}").write_bytes(b"")
    path = str(tmp_path / "СПИСОК.xlsm")
    assert find_excel_file(path) == path


def test_no_book_with_either_extension_gives_none(tmp_path):
    (tmp_path / "~$СПИСОК.xlsx").write_bytes(b"")  # файл блокування Excel - не книга
    assert find_excel_file(str(tmp_path / "СПИСОК.xlsx")) is None
    assert os.listdir(tmp_path) == ["~$СПИСОК.xlsx"]
