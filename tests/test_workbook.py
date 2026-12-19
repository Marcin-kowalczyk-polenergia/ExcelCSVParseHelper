"""Run from the kit root after installing the wheel."""
import inspect
import io
from contextlib import nullcontext
import json
import os
from tempfile import SpooledTemporaryFile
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


@pytest.mark.parametrize(("split", "expected"), [
    (helper.split_positives, [0, 0, 0, 0, 0, 3]),
    (helper.split_negatives, [-2, 0, 0, 0, 0, 0]),
])
def test_split_handles_numeric_and_text_nan(split, expected):
    assert split([-2, float("nan"), "NaN", " +nAn ", "-NAN", 3]) == expected
    with pytest.raises(TypeError):
        split(["unknown"])


@pytest.mark.parametrize("strict", [False, True])
def test_bad_stream_save_preserves_original(strict):
    from datetime import datetime, timezone
    from io import BytesIO

    stream = BytesIO()
    Workbook().save(stream)
    original = stream.getvalue()
    data = {"A1": datetime(2026, 1, 1, tzinfo=timezone.utc)}
    if strict:
        with pytest.raises(TypeError, match="(?i)timezone"):
            helper.insert_data_to_excel(stream, data, "Sheet", raise_on_error=True)
    else:
        assert helper.insert_data_to_excel(stream, data, "Sheet") is False
    assert stream.getvalue() == original


def test_stream_rewrite_replaces_old_archive():
    from io import BytesIO
    from random import Random
    from string import ascii_letters

    class ShortWriteStream(BytesIO):
        def write(self, block):
            assert len(block) <= 64 * 1024
            return super().write(block[:8192])

    source = BytesIO()
    book = Workbook()
    rng = Random(783)
    for i in range(1, 81):
        book.active.cell(i, 1, "".join(rng.choices(ascii_letters, k=2000)))
    book.save(source)
    stream = ShortWriteStream(source.getvalue())
    assert helper.insert_data_to_excel(stream, {"B1": 47}, "Sheet", raise_on_error=True)
    saved = load_workbook(stream)
    try:
        assert saved.active["B1"].value == 47
    finally:
        saved.close()
    assert helper.insert_data_to_excel(stream, {f"A{i}": None for i in range(1, 81)}, "Sheet")
    end_of_write = stream.tell()
    assert len(stream.getvalue()) == end_of_write < len(source.getvalue())
    saved = load_workbook(stream)
    try:
        assert saved.active["A1"].value is None
        assert saved.active["B1"].value == 47
    finally:
        saved.close()


@pytest.mark.parametrize("size", [32766, 32767, 32768])
@pytest.mark.parametrize("strict", [False, True])
def test_excel_text_limit_warns_only_on_truncation(tmp_path, size, strict):
    import warnings

    path = tmp_path / "report.xlsx"
    Workbook().save(path)
    text = "x" * size
    with warnings.catch_warnings(record=True) as caught:
        warnings.simplefilter("always", UserWarning)
        assert helper.insert_data_to_excel(path, {"B2": text}, "Sheet", raise_on_error=strict)
    messages = [str(w.message) for w in caught if issubclass(w.category, UserWarning)]
    if size > 32767:
        assert len(messages) == 1
        assert "Sheet!B2" in messages[0]
        assert "32,768" in messages[0] and "32,767" in messages[0]
    else:
        assert messages == []
    book = load_workbook(path)
    try:
        assert book.active["B2"].value == text[:32767]
    finally:
        book.close()


def test_split_infinity_text_after_workbook_read(tmp_path):
    path = tmp_path / "report.xlsx"
    Workbook().save(path)
    tokens = ["inf", "+INF", " -Inf ", "Infinity", "+infinity", "-INFINITY"]
    cells = {f"A{i}": value for i, value in enumerate(tokens, 1)}
    assert helper.insert_data_to_excel(path, cells, "Sheet", raise_on_error=True)
    values = helper.parse_range(path, "Sheet", 1, len(tokens), 1, 1)
    assert values == tokens

    inf = float("inf")
    assert helper.split_positives(values) == [inf, inf, 0, inf, inf, 0]
    assert helper.split_negatives(values) == [0, 0, -inf, 0, 0, -inf]
    for split in (helper.split_positives, helper.split_negatives):
        assert split(values, zero_nonfinite=True) == [0] * len(tokens)


@pytest.mark.parametrize("split", [helper.split_positives, helper.split_negatives])
def test_split_decimal_nan_and_other_text(split):
    from decimal import Decimal

    assert split([Decimal("NaN"), Decimal("sNaN")]) == [0, 0]
    for text in ("offline", "1e999"):
        with pytest.raises(TypeError):
            split([text])


def test_zero_nonfinite_write_and_split(tmp_path):
    from decimal import Decimal

    path = tmp_path / "report.xlsx"
    Workbook().save(path)
    values = [float("nan"), float("inf"), float("-inf"), " +NaN ", "+Infinity",
              " -INF ", "1e999", Decimal("-Infinity")]
    data = {f"A{i}": value for i, value in enumerate(values, 1)}
    data.update(B1="2,45", B2="offline")
    assert helper.insert_data_to_excel(path, data, "Sheet", zero_nonfinite=True)
    saved = load_workbook(path)
    try:
        assert [saved.active[key].value for key in data] == [0] * len(values) + [2.45, "offline"]
    finally:
        saved.close()
    split = helper.split_on_header("MW", "MW", [*values, -2, 3], zero_nonfinite=True)
    assert split["positive_list"] == [0] * len(values) + [0, 3]
    assert split["negative_list"] == [0] * len(values) + [-2, 0]
    assert helper.split_positives([float("inf")]) == [float("inf")]
    assert helper.split_negatives([float("-inf")]) == [float("-inf")]
    with pytest.raises(TypeError):
        helper.split_positives(["offline"], zero_nonfinite=True)


@pytest.mark.parametrize("strict", [False, True])
def test_append_mode_preserves_original_workbook(tmp_path, strict, capsys):
    path = tmp_path / "report.xlsx"
    book = Workbook()
    book.active["A1"] = "original"
    book.save(path)
    book.close()
    original = path.read_bytes()
    with path.open("a+b") as stream:
        if strict:
            with pytest.raises(ValueError, match="append mode"):
                helper.insert_data_to_excel(stream, {"A1": None}, "Sheet", raise_on_error=True)
        else:
            assert helper.insert_data_to_excel(stream, {"A1": None}, "Sheet") is False
            assert "append mode" in capsys.readouterr().out
    assert path.read_bytes() == original
    with path.open("r+b") as stream:
        assert helper.insert_data_to_excel(stream, {"A1": 47}, "Sheet", raise_on_error=True)
    saved = load_workbook(path)
    try:
        assert saved.active["A1"].value == 47
    finally:
        saved.close()


@pytest.mark.parametrize("buffering", [0, 8192])
@pytest.mark.parametrize("strict", [False, True])
def test_hidden_append_descriptor_preserves_bytes(tmp_path, strict, buffering):
    path = tmp_path / "report.xlsx"
    book = Workbook()
    book.save(path)
    book.close()
    original = path.read_bytes()
    with os.fdopen(os.open(path, os.O_RDWR | os.O_APPEND), "r+b", buffering) as stream:
        assert "a" not in stream.mode
        if strict:
            with pytest.raises(ValueError, match="append mode"):
                helper.insert_data_to_excel(stream, {"A1": 47}, "Sheet", raise_on_error=True)
        else:
            assert helper.insert_data_to_excel(stream, {"A1": 47}, "Sheet") is False
    assert path.read_bytes() == original


@pytest.mark.parametrize("buffering", [0, 8192])
def test_read_write_descriptor_updates_and_reopens(tmp_path, buffering):
    path = tmp_path / "report.xlsx"
    book = Workbook()
    book.save(path)
    book.close()
    with os.fdopen(os.open(path, os.O_RDWR), "r+b", buffering) as stream:
        assert helper.insert_data_to_excel(stream, {"A1": 47}, "Sheet", raise_on_error=True)
        assert not stream.closed
    saved = load_workbook(path)
    try:
        assert saved.active["A1"].value == 47
    finally:
        saved.close()


class WorkbookFile(io.FileIO):
    pass


class WorkbookBuffer(io.BufferedRandom):
    pass


@pytest.mark.parametrize(("raw_type", "buffer_type"), [
    (WorkbookFile, None),
    (WorkbookFile, io.BufferedRandom),
    (io.FileIO, WorkbookBuffer),
])
@pytest.mark.parametrize("append", [False, True])
def test_workbook_descriptor_subclasses(tmp_path, raw_type, buffer_type, append):
    path = tmp_path / "report.xlsx"
    book = Workbook()
    book.active["A1"] = "old" * 5000
    book.save(path)
    book.close()
    original = path.read_bytes()
    flags = os.O_RDWR | (os.O_APPEND if append else 0)
    with raw_type(os.open(path, flags), "r+b") as raw:
        with (buffer_type(raw) if buffer_type else nullcontext(raw)) as stream:
            assert "a" not in stream.mode
            if append:
                assert helper.insert_data_to_excel(stream, {"A1": None}, "Sheet") is False
            else:
                assert helper.insert_data_to_excel(stream, {"A1": None}, "Sheet", raise_on_error=True)
    if append:
        assert path.read_bytes() == original
    saved = load_workbook(path)
    try:
        assert saved.active["A1"].value == ("old" * 5000 if append else None)
    finally:
        saved.close()


def test_buffered_stream_visible_before_caller_closes_it(tmp_path):
    path = tmp_path / "report.xlsx"
    book = Workbook()
    book.save(path)
    book.close()
    with path.open("r+b", buffering=64 * 1024) as stream:
        assert helper.insert_data_to_excel(stream, {"B1": "updated"}, "Sheet")
        saved = load_workbook(path)
        try:
            assert saved.active["B1"].value == "updated"
        finally:
            saved.close()


@pytest.mark.parametrize("strict", [False, True])
def test_flush_failure_is_a_write_failure(strict):
    from io import BytesIO

    class FailingFlush(BytesIO):
        def flush(self):
            raise OSError("flush failed")

    initial = BytesIO()
    book = Workbook()
    book.save(initial)
    book.close()
    stream = FailingFlush(initial.getvalue())
    if strict:
        with pytest.raises(OSError, match="flush failed"):
            helper.insert_data_to_excel(stream, {"A1": 47}, "Sheet", raise_on_error=True)
    else:
        assert helper.insert_data_to_excel(stream, {"A1": 47}, "Sheet") is False


def test_spooled_workbook_stays_in_memory():
    with SpooledTemporaryFile(max_size=1024 * 1024) as stream:
        book = Workbook()
        book.save(stream)
        book.close()
        assert helper.insert_data_to_excel(stream, {"A1": 47}, "Sheet", raise_on_error=True)
        assert not stream._rolled
        stream.seek(0)
        saved = load_workbook(stream)
        try:
            assert saved.active["A1"].value == 47
        finally:
            saved.close()


def test_zero_nonfinite_preserves_large_rationals():
    from fractions import Fraction

    value = Fraction(10**400, 3)
    assert helper.split_positives([value], zero_nonfinite=True) == [value]
    assert helper.split_negatives([-value], zero_nonfinite=True) == [-value]


def test_zero_nonfinite_extended_precision():
    import numpy as np

    if np.finfo(np.longdouble).maxexp <= np.finfo(float).maxexp:
        pytest.skip("longdouble has no additional exponent range on this platform")
    value = np.longdouble("1e400")
    assert helper.split_positives([value], zero_nonfinite=True) == [value]
    assert helper.split_negatives([-value], zero_nonfinite=True) == [-value]
    for token in ("nan", "inf", "-inf"):
        assert helper.check_isnumber(np.longdouble(token), zero_nonfinite=True) == 0
