from unittest.mock import Mock

import pytest

from ExcelCSVParseHelper import close_excel_file_if_open, core


@pytest.fixture
def workbooks(monkeypatch):
    monkeypatch.setattr(core, "_IS_WINDOWS", True)
    process = Mock(info={"name": "EXCEL.EXE"})
    psutil = Mock()
    psutil.process_iter.return_value = [process]
    monkeypatch.setattr(core, "psutil", psutil)
    automation = Mock()
    books = []
    automation.client.Dispatch.return_value.Workbooks = books
    monkeypatch.setattr(core, "win32com", automation)
    return books


def test_does_not_close_same_name_in_another_directory(tmp_path, workbooks):
    target = tmp_path / "report.xlsx"
    other = tmp_path / "archive" / target.name
    other.parent.mkdir()
    for path in (target, other):
        path.touch()
    book = Mock(FullName=str(other))
    workbooks.append(book)

    closed = close_excel_file_if_open(str(target))

    book.Close.assert_not_called()
    assert closed is False


def test_relative_path_matches_saved_workbook(tmp_path, monkeypatch, workbooks):
    monkeypatch.chdir(tmp_path)
    target = tmp_path / "report.xlsx"
    target.touch()
    unsaved = Mock(FullName=target.name)
    saved = Mock(FullName=str(target))
    workbooks.extend([unsaved, saved])

    assert close_excel_file_if_open(target.name) is True
    unsaved.Close.assert_not_called()
    saved.Close.assert_called_once_with(SaveChanges=True)
