import io
from contextlib import redirect_stdout
from unittest.mock import patch

import pytest
from openpyxl import Workbook, load_workbook

from ExcelCSVParseHelper import insert_data_to_excel


@pytest.mark.parametrize("options", [{}, {"raise_on_error": True}])
def test_saved_value(tmp_path, options):
    path = tmp_path / "report.xlsx"
    workbook = Workbook()
    workbook.save(path)
    workbook.close()

    assert insert_data_to_excel(path, {"A1": 42}, "Sheet", **options) is True
    saved = load_workbook(path)
    try:
        assert saved.active["A1"].value == 42
    finally:
        saved.close()


def test_save_failure(tmp_path, capsys):
    with patch("ExcelCSVParseHelper.core.load_workbook") as load:
        book = load.return_value
        book.save.side_effect = PermissionError("locked")
        assert insert_data_to_excel(tmp_path / "a.xlsx", {}, "Sheet") is False
        book.close.assert_called_once_with()
    output = capsys.readouterr().out
    assert "WARNING:" in output and "PermissionError: locked" in output


def test_strict_save_failure(tmp_path, capsys):
    error = PermissionError("locked")
    with patch("ExcelCSVParseHelper.core.load_workbook") as load:
        book = load.return_value
        book.save.side_effect = error
        with pytest.raises(PermissionError) as caught:
            insert_data_to_excel(tmp_path / "a.xlsx", {}, "Sheet", raise_on_error=True)
        assert caught.value is error
        book.close.assert_called_once_with()
    assert "WARNING:" not in capsys.readouterr().out


def test_missing_sheet(tmp_path):
    path = tmp_path / "report.xlsx"
    book = Workbook()
    book.save(path)
    book.close()
    assert insert_data_to_excel(path, {}, "Missing") is False
    with pytest.raises(KeyError):
        insert_data_to_excel(path, {}, "Missing", raise_on_error=True)


def test_missing_workbook(tmp_path):
    path = tmp_path / "missing.xlsx"
    assert insert_data_to_excel(path, {}, "Sheet") is False
    with pytest.raises(FileNotFoundError):
        insert_data_to_excel(path, {}, "Sheet", raise_on_error=True)


def test_options_are_keyword_only():
    with pytest.raises(TypeError):
        insert_data_to_excel("a.xlsx", {}, "Sheet", True)


@pytest.fixture
def unicode_workbook(tmp_path):
    path = tmp_path / "測定.xlsx"
    book = Workbook()
    book.save(path)
    book.close()
    return path


def test_unencodable_success_message_preserves_save(unicode_workbook):
    with io.TextIOWrapper(io.BytesIO(), encoding="cp1254") as out, redirect_stdout(out):
        assert insert_data_to_excel(unicode_workbook, {"A1": 34}, "Sheet") is True

    saved = load_workbook(unicode_workbook)
    try:
        assert saved.active["A1"].value == 34
    finally:
        saved.close()


def test_unencodable_warning_preserves_failure(unicode_workbook):
    with io.TextIOWrapper(io.BytesIO(), encoding="cp1254") as out, redirect_stdout(out):
        assert insert_data_to_excel(unicode_workbook, {}, "Missing") is False
        with pytest.raises(KeyError):
            insert_data_to_excel(unicode_workbook, {}, "Missing", raise_on_error=True)
