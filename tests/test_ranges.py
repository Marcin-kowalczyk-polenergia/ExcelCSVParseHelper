import inspect
from unittest.mock import patch
import pytest
from openpyxl import Workbook, load_workbook
import ExcelCSVParseHelper as api
from ExcelCSVParseHelper import core, legacy


@pytest.fixture
def book(tmp_path):
    path = tmp_path / "input.xlsx"
    wb = Workbook()
    for row in [["title"], [1, 21, 22], [2, 31, 32], [3, None, 0]]:
        wb.active.append(row)
    wb.save(path)
    wb.close()
    return str(path)


@pytest.mark.parametrize("module", [api, legacy])
def test_signatures(module):
    assert str(inspect.signature(module.parse_range)) == (
        "(source_path=None, sheet=None, start_row=None, end_row=None, "
        "start_column=None, end_column=None, *, zero_nonfinite=False)")
    assert str(inspect.signature(module.parse_from_excel)) == (
        "(base_path, source_sheet, start_row, end_row, start_column, end_column, "
        "file_path, header, include_header, prefix_letter, start_int, *, zero_nonfinite=False)")


@pytest.mark.parametrize("start,end,expected", [
    (2, 3, [21, 22, 31, 32]), (2, 4, [21, 22, 31, 32, 0]),
    (3, 3, [31, 32]), (3, None, [31, 32]), (5, 6, []),
    (4, 5, [0]), (None, 2, [21, 22]),
])
def test_ranges(book, start, end, expected):
    assert api.parse_range(book, "Sheet", start, end, 2, 3) == expected


def test_defaults(book):
    assert api.parse_range(book, "Sheet") == ["title"]
    assert api.parse_range(book, "Sheet", start_row=2) == [1, 21, 22]
    assert legacy.parse_range(book, "Sheet", 2, 4, 2, 3) == [21, 22]
    assert legacy.parse_range(book, "Sheet", None, 3) == ["title"]


@pytest.mark.parametrize("module,values", [(api, [21, 22, 31, 32, 0]), (legacy, [21, 22])])
@pytest.mark.parametrize("header", [True, False])
def test_round_trip(book, tmp_path, module, values, header):
    out = str(tmp_path / "out.xlsx")
    wb = Workbook()
    wb.active["B5"] = "untouched"
    wb.save(out)
    wb.close()
    data = module.parse_from_excel(book, "Sheet", 2, 4, 2, 3, out, "label", header, "B", 1)
    seq = (["label"] if header else []) + values
    assert data == {"file_path": out, "column_insert": {
        f"B{i}": value for i, value in enumerate(seq, 2)}}
    api.insert_data_to_excel(out, data["column_insert"], sheet_arg="Sheet")
    wb = load_workbook(out)
    try:
        assert [wb.active[f"B{i}"].value for i in range(2, 2 + len(seq))] == seq
        if module is legacy:
            assert wb.active["B5"].value == "untouched"
    finally:
        wb.close()


@pytest.mark.parametrize("module", [api, legacy])
def test_none_end(book, module):
    result = module.parse_from_excel(book, "Sheet", 2, None, 2, 3, "out.xlsx",
                                     None, False, "D", 0)
    assert result["column_insert"] == {"D1": 21, "D2": 22}


@pytest.mark.parametrize("case", ["missing", "conversion", "success"])
def test_closes(book, case):
    wb = load_workbook(book)
    with patch.object(core, "load_workbook", return_value=wb), patch.object(
            wb, "close", wraps=wb.close) as close:
        if case == "missing":
            with pytest.raises(KeyError):
                api.parse_range(book, "missing")
        elif case == "conversion":
            with patch.object(core, "check_isnumber", side_effect=ValueError):
                with pytest.raises(ValueError):
                    api.parse_range(book, "Sheet", 2, 4)
        else:
            api.parse_range(book, "Sheet")
        close.assert_called_once()


@pytest.mark.parametrize("module,expected", [(api, [0, 0, -2]), (legacy, [0, 0])])
def test_read_nonfinite_as_zero(tmp_path, module, expected):
    path = tmp_path / "text.xlsx"
    wb = Workbook()
    wb.active.append(["NaN", None, "-INF"])
    wb.active.append([-2])
    wb.save(path)
    wb.close()
    assert module.parse_range(path, "Sheet", 1, 2, 1, 3, zero_nonfinite=True) == expected
    mapping = module.parse_from_excel(path, "Sheet", 1, 2, 1, 3, "out.xlsx",
                                      None, False, "D", 0, zero_nonfinite=True)
    assert list(mapping["column_insert"].values()) == expected
