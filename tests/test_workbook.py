"""Run from the kit root after installing the wheel."""
import inspect
import json
from importlib.metadata import distribution
from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook
import ExcelCSVParseHelper as helper


def test_installed_wheel():
    package = distribution("ExcelCSVParseHelper")
    manifest = Path(__file__).resolve().parents[1] / ".release-please-manifest.json"
    expected_version = json.loads(manifest.read_text(encoding="utf-8"))["."]
    assert package.version == expected_version
    assert Path(helper.__file__).resolve() == Path(
        package.locate_file("ExcelCSVParseHelper/__init__.py")
    ).resolve()


@pytest.mark.parametrize("function", [helper.prepare_cells, helper.set_source])
def test_legacy_is_keyword_only(function):
    flag = inspect.signature(function).parameters["legacy_skip_mode"]
    assert flag.kind == inspect.Parameter.KEYWORD_ONLY
    assert flag.default is False


def test_historical_defaults():
    assert helper.prepare_cells() == ["A2"]
    assert helper.prepare_cells("B", 3, 1, False) == ["B2", "B3", "B4", "B5", "B6"]


def test_nonfinite_text_survives_workbook_round_trip(tmp_path):
    path = tmp_path / "report.xlsx"
    workbook = Workbook()
    workbook.save(path)
    workbook.close()

    data = {"A1": "NaN", "B1": " -INF ", "C1": "1e999", "D1": "2,45", "E1": "-1.2e2"}
    assert helper.insert_data_to_excel(path, data, "Sheet")

    expected = ["NaN", " -INF ", "1e999", 2.45, -120]
    workbook = load_workbook(path)
    try:
        assert [cell.value for cell in workbook.active[1]] == expected
    finally:
        workbook.close()
    assert helper.parse_range(path, "Sheet", 1, 1, 1, 5) == expected


def test_serialization_failure_preserves_workbook(tmp_path, capsys):
    from datetime import datetime, timezone

    path = tmp_path / "report.xlsx"
    workbook = Workbook()
    workbook.active["A1"] = "original"
    workbook.save(path)
    workbook.close()
    original = path.read_bytes()

    # openpyxl accepts an aware datetime on assignment but rejects it on save.
    value = datetime(2026, 1, 1, tzinfo=timezone.utc)
    helper.insert_data_to_excel(path, {"A1": value}, "Sheet")

    assert "timezone" in capsys.readouterr().out.lower()
    assert path.read_bytes() == original


@pytest.mark.parametrize("skip", [False, True])
@pytest.mark.parametrize("legacy", [None, False, True], ids=["omitted", "off", "on"])
@pytest.mark.parametrize("start", [0, 3])
@pytest.mark.parametrize("header", [False, True])
def test_saved_cells(tmp_path, skip, legacy, start, header):
    source = tmp_path / "input.csv"
    book = tmp_path / "output.xlsx"
    values = "ABCDEFGHIJK"
    source.write_text("value;other\n" + "".join(f"{v};x\n" for v in values), encoding="utf-8")
    wb = Workbook()
    for row in range(1, 21):
        wb.active[f"AA{row}"] = f"keep{row}"
    wb.save(book)
    wb.close()

    options = {} if legacy is None else {"legacy_skip_mode": legacy}
    data = helper.set_source(
        ["value"], str(book), "AA", skip, "value", start_int=start,
        base_path=str(source), sep=";", include_header=header, header="HEAD", **options
    )
    helper.insert_data_to_excel(str(book), data["column_insert"], sheet_arg="Sheet")

    rows = list(range(1, 13))
    if skip:
        rows = ([1, 2, 3, 4, 6, 6, 7, 8, 9, 11, 11, 12] if legacy
                else [1, 2, 3, 4, 6, 7, 8, 9, 11, 12, 13, 14])
    expected = [f"keep{i}" for i in range(1, 21)]
    for row, value in zip(rows, (["HEAD"] if header else []) + list(values)):
        expected[start + row - 1] = value
    wb = load_workbook(book)
    try:
        assert [wb.active[f"AA{i}"].value for i in range(1, 21)] == expected
    finally:
        wb.close()
