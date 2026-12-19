import gzip
from pathlib import Path
import pytest
from ExcelCSVParseHelper import prepare_source, sniff_delimiter, tag_scanner_csv_helper_v5 as scan


@pytest.mark.parametrize("legacy", [False, True])
def test_prepare_source_with_closed_stdout(tmp_path, monkeypatch, caplog, legacy):
    path = tmp_path / "input.csv"
    path.write_text("value,unit\nprivate-reading,kW\n", encoding="utf-8")
    caplog.set_level("DEBUG", logger="ExcelCSVParseHelper.core")
    with open(tmp_path / "output.txt", "w") as closed:
        pass
    with monkeypatch.context() as patch:
        patch.setattr("sys.stdout", closed)
        data = prepare_source(None, base_path=path, sep=",", white_list=False,
                              columns_to_drop=["unit"], legacy_drop=legacy)
    assert data.to_dict("list") == {"value": ["private-reading"]}
    assert "private-reading" not in caplog.text


@pytest.fixture(params=[".csv", ".csv.gz"])
def cities(tmp_path, request):
    path = tmp_path / ("cities" + request.param)
    writer = gzip.open if request.param.endswith("gz") else open
    with writer(path, "wt", encoding="utf-8", newline="") as stream:
        stream.write("id,city\n1\n2,Ankara\n3\n4,\n5,Ankara\n")
    return str(path)


@pytest.mark.parametrize("word,options,expected", [
    ("Ankara", dict(columns_by_name=["city"]), 3),
    ("Ankara", dict(columns=[1], occurrence=2), 6),
    ("", dict(columns_by_name=["city"]), 5),
    ("1", dict(columns=[1, 0]), 2),
    ("Ankara", dict(columns=[-1, -3]), 3),
    ("2", dict(columns=[-2]), 3),
    ("Ankara", dict(columns=[8]), -1),
    ("Ankara", dict(columns=[1], exclude_header=True, pandas_convention=True), 1),
    ("Ankara", {}, 3),
])
def test_short_records(cities, word, options, expected):
    assert scan(cities, word, delimiter=",", exact=True, **options) == expected


def test_unknown_column(cities):
    with pytest.raises(ValueError, match="not found"):
        scan(cities, "Ankara", columns_by_name=["country"], delimiter=",")


def test_blank_record(tmp_path):
    p = tmp_path / "short.csv"
    p.write_text("id,city\n\n1\n2,Ankara\n", encoding="utf-8")
    assert scan(str(p), "nka", columns=[1], delimiter=",") == 4


@pytest.mark.parametrize("suffix", [".GZ", ".Gzip"])
def test_compressed_suffix(tmp_path, suffix):
    path = tmp_path / ("cities.csv" + suffix)
    with gzip.open(path, "wt", encoding="utf-8", newline="") as stream:
        stream.write("id,city\n1,Ankara\n")
    assert scan(str(path), "Ankara", columns=[1], exact=True) == 2


@pytest.fixture(params=[".csv", ".csv.gz"])
def signed_csv(tmp_path, request):
    path = tmp_path / ("regions" + request.param)
    writer = gzip.open if request.param.endswith(".gz") else open
    with writer(path, "wt", encoding="utf-8-sig", newline="") as stream:
        stream.write('"city,name",region,code\r\nIzmir,Aegean,A\r\n')
    return str(path)


def test_scan_bom_before_quoted_header(signed_csv):
    assert scan(signed_csv, "A", columns_by_name=["region"], exact=True) == -1
    assert scan(signed_csv, "Aegean", columns_by_name=["region"], exact=True) == 2
    assert scan(signed_csv, "Izmir", columns_by_name=["city,name"], exact=True) == 2


def test_sniff_bom_before_quoted_header(signed_csv):
    assert sniff_delimiter(signed_csv, [",", ";"]) == ","


def test_prepare_source_bom_before_quoted_header(signed_csv):
    source = prepare_source(base_path=signed_csv, sep=",", columns_to_keep=["region"])
    assert source["region"].tolist() == ["Aegean"]


def test_prepare_source_open_utf8_stream(tmp_path):
    path = tmp_path / "regions.csv"
    path.write_text("city,region\nIzmir,Aegean\n", encoding="utf-8")
    with path.open(encoding="utf-8") as stream:
        source = prepare_source(base_path=stream, sep=",", columns_to_keep=["region"])
    assert source["region"].tolist() == ["Aegean"]


def test_scan_path_object(signed_csv):
    assert scan(Path(signed_csv), "Aegean", columns_by_name=["region"], exact=True) == 2


def test_sniff_filesystem_path_protocol(signed_csv):
    class SourcePath:
        def __fspath__(self):
            return signed_csv

    assert sniff_delimiter(SourcePath(), [",", ";"]) == ","


def test_one_column_through_to_workbook_stream():
    from io import BytesIO, StringIO
    from openpyxl import Workbook, load_workbook
    from ExcelCSVParseHelper import set_source, insert_data_to_excel

    stream = BytesIO()
    book = Workbook()
    book.save(stream)
    book.close()
    result = set_source(["value"], file_path=stream, prefix_letter="A",
                        start_int=0, column_target="value", base_path=StringIO("value\n10\n20\n"))
    assert result["file_path"] is stream
    assert insert_data_to_excel(stream, result["column_insert"], "Sheet", raise_on_error=True)
    saved = load_workbook(stream)
    try:
        assert [saved.active[key].value for key in ("A1", "A2")] == [10, 20]
    finally:
        saved.close()


@pytest.mark.parametrize("delimiter", [",", ";", "\t", "|", ":"])
def test_infer_two_columns(tmp_path, delimiter):
    path = tmp_path / "input.csv.gz"
    with gzip.open(path, "wt", encoding="utf-8-sig") as out:
        out.write(f'value{delimiter}unit\n10{delimiter}MW\n20{delimiter}kW\n')
    frame = prepare_source(None, base_path=path)
    assert frame.to_dict("list") == {"value": [10, 20], "unit": ["MW", "kW"]}


@pytest.mark.parametrize("sep", ["\t", " "])
def test_whitespace_delimited_empty_header_keeps_first_data_row(sep):
    from io import StringIO

    source = StringIO(f"{sep}{sep}\n1{sep}2{sep}3\n4{sep}5{sep}6\n")
    frame = prepare_source(None, base_path=source)
    assert list(frame) == ["Unnamed: 0", "Unnamed: 1", "Unnamed: 2"]
    assert frame.values.tolist() == [[1, 2, 3], [4, 5, 6]]


def test_whitespace_preamble_before_semicolon_header():
    from io import StringIO

    frame = prepare_source(None, base_path=StringIO("   \nitem;unit\nx;MW\n"))
    assert frame.to_dict("list") == {"item": ["x"], "unit": ["MW"]}


def test_infer_from_forward_only_text():
    from io import StringIO, UnsupportedOperation

    class ForwardOnly(StringIO):
        def seek(self, *args):
            raise UnsupportedOperation("seek")

    source = ForwardOnly('ignored\n\nvalue\n"Warsaw, Poland"\nGdansk\n')
    source.readline()
    frame = prepare_source(None, base_path=source, white_list=False)
    assert frame.to_dict("list") == {"value": ["Warsaw, Poland", "Gdansk"]}
    assert not source.closed


def test_set_source_keeps_destination_path_string(tmp_path):
    from io import StringIO
    from ExcelCSVParseHelper import set_source

    path = tmp_path / "report.xlsx"
    result = set_source(["value"], file_path=path, prefix_letter="A",
                        column_target="value", base_path=StringIO("value\n10\n"))
    assert result["file_path"] == str(path)


@pytest.mark.parametrize(("header", "rows", "sep"), [
    ("A_B", ["1_2", "3_4"], "_"),
    ("AxB", ["1x2", "3x4"], "x"),
    ("190", ["293", "495"], "9"),
    ("A:B", ["1:2", "3:4"], ":"),
    ("A_B", ['"one,two"_2', '"three;four"_4'], "_"),
])
def test_inferred_separator_matches_original_reader(header, rows, sep):
    from io import StringIO
    import pandas

    source = "\n".join([header, *rows]) + "\n"
    original = pandas.read_csv(StringIO(source), sep=None, engine="python")
    explicit = pandas.read_csv(StringIO(source), sep=sep, engine="python")
    pandas.testing.assert_frame_equal(original, explicit)
    actual = prepare_source(None, base_path=StringIO(source))
    pandas.testing.assert_frame_equal(actual, explicit)


@pytest.mark.parametrize("header", ["value", "total_MW"])
def test_one_column_name_survives_inference(header):
    from io import StringIO

    frame = prepare_source(None, base_path=StringIO(f"{header}\n10\n20\n"))
    assert frame.to_dict("list") == {header: [10, 20]}


def test_infer_with_blank_first_data_line_and_quoted_newline():
    from io import StringIO

    frame = prepare_source(None, base_path=StringIO('A_B\n\n"one\ntwo"_2\nthree_4\n'))
    assert frame.to_dict("list") == {"A": ["one\ntwo", "three"], "B": [2, 4]}


def test_one_accidental_match_does_not_split_column():
    from io import StringIO

    frame = prepare_source(None, base_path=StringIO("value\nvery\nother\n"))
    assert frame.to_dict("list") == {"value": ["very", "other"]}


@pytest.mark.parametrize("sep", [",", ";", "\t", "|", "^", "~"])
def test_conventional_separator_with_identifiers_and_quoted_values(sep):
    import csv
    from io import StringIO

    source = StringIO()
    writer = csv.writer(source, delimiter=sep)
    writer.writerow(["power_meter", "V", "v", "Ł"])
    rows = [["main_meter", "V", "v", "Łódź"], ["backup_meter", "v", "V", f"Ł{sep}V"]]
    writer.writerows(rows)
    source.seek(0)
    frame = prepare_source(None, base_path=source)
    assert list(frame) == ["power_meter", "V", "v", "Ł"]
    assert frame.values.tolist() == rows


@pytest.mark.parametrize(("name", "values"), [
    ("power_meter", ["main_meter", "backup_meter"]),
    ("Ł", ["Ł", "Łódź"]), ("V", ["V", "V1"]), ("v", ["v", "v2"]),
    ("value", ["v1", "v2"]),
])
def test_single_column_identifiers(name, values):
    from io import StringIO

    source = StringIO("\n".join([name, *values]))
    assert prepare_source(None, base_path=source).to_dict("list") == {name: values}


@pytest.mark.parametrize("sep", ["Ł", "V", "v", "_"])
def test_explicit_unusual_separators(sep):
    from io import StringIO

    source = StringIO(f"left{sep}right\n1{sep}2\n")
    assert prepare_source(None, base_path=source, sep=sep).to_dict("list") == {
        "left": [1], "right": [2],
    }


def test_caret_beats_repeated_underscore():
    from io import StringIO

    source = StringIO("power_meter^unit\nmain_meter^MW\nbackup_meter^MW\n")
    assert prepare_source(None, base_path=source).to_dict("list") == {
        "power_meter": ["main_meter", "backup_meter"], "unit": ["MW", "MW"],
    }


@pytest.mark.parametrize("sep", ["_", ":", "x", "9", ";", "^"])
@pytest.mark.parametrize("body", ["", "1{sep}2\n3\n", "3\n1{sep}2\n"])
def test_ragged_and_header_only_csv_match_released_reader(sep, body):
    from io import StringIO
    import pandas

    header = "190" if sep == "9" else f"A{sep}B"
    text = header + "\n" + body.format(sep=sep)
    expected = pandas.read_csv(StringIO(text), sep=sep, engine="python")
    historical = pandas.read_csv(StringIO(text), sep=None, engine="python")
    pandas.testing.assert_frame_equal(historical, expected)
    actual = prepare_source(None, base_path=StringIO(text))
    pandas.testing.assert_frame_equal(actual, expected)


def test_lowercase_header_with_underscore_delimited_numbers():
    from io import StringIO

    text = "left_right\n1_2\n3_4\n"
    assert prepare_source(None, base_path=StringIO(text)).to_dict("list") == {
        "left": [1, 3], "right": [2, 4],
    }


def test_all_sampled_records_can_omit_the_last_field():
    from io import StringIO
    import pandas

    text = "A_B\n1\n3\n"
    expected = pandas.read_csv(StringIO(text), sep="_")
    pandas.testing.assert_frame_equal(prepare_source(None, base_path=StringIO(text)), expected)
