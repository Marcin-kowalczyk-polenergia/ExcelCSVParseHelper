from datetime import date, datetime
from unittest.mock import patch

import pandas
from openpyxl import Workbook, load_workbook
import pytest

from ExcelCSVParseHelper import get_date, get_weekday
from ExcelCSVParseHelper import core


def make_report(tmp_path, value):
    path = tmp_path / "report.xlsx"
    book = Workbook()
    book.active.title = "Report"
    book.active["A1"] = value
    book.save(path)
    book.close()
    return path


@pytest.mark.parametrize("value", [date(2027, 1, 15), datetime(2027, 1, 15, 23), "2027-1-15"])
def test_workbook_and_explicit_dates(tmp_path, value):
    path = make_report(tmp_path, value)
    assert get_date(path, "Report") == "2027-01-15"
    assert get_date(date_value=value) == "2027-01-15"
    assert get_weekday(value) == "Fri"


@pytest.mark.parametrize("value", [None, "2027-02-29", "04/03/2027", 123])
def test_bad_workbook_date_names_cell_and_closes(tmp_path, value):
    path = make_report(tmp_path, value)
    book = load_workbook(path)
    with patch.object(core, "load_workbook", return_value=book), patch.object(
        book, "close", wraps=book.close
    ) as close:
        with pytest.raises(ValueError, match=r"report\.xlsx.*Report!A1"):
            get_date(path, "Report")
        close.assert_called_once_with()


def test_explicit_format(tmp_path):
    path = make_report(tmp_path, "05/04/2027")
    assert get_date(path, "Report", date_format="%d/%m/%Y") == "2027-04-05"
    assert get_date(date_value="05/04/2027", date_format="%m/%d/%Y") == "2027-05-04"
    assert get_weekday("05/04/2027", date_format="%d/%m/%Y") == "Mon"


def test_overrides_skip_workbook(tmp_path):
    path = tmp_path / "missing.xlsx"
    before = date.today().isoformat()
    result = get_date(path, "Report", use_today=True)
    assert result in {before, date.today().isoformat()}
    assert get_date(path, "Report", date_value="2024-02-29") == "2024-02-29"
    with pytest.raises(ValueError, match="use_today or date_value"):
        get_date(path, "Report", use_today=True, date_value="2024-02-29")
    with pytest.raises(ValueError):
        get_date(path, "Report", date_value="")


def test_invalid_weekday_preserves_fallback(capsys):
    assert get_weekday("05/04/2027") is None
    assert "error:" in capsys.readouterr().out


def test_missing_pandas_date():
    assert get_weekday(pandas.NaT) is None
    with pytest.raises(ValueError, match="date is blank"):
        get_date(date_value=pandas.NaT)
