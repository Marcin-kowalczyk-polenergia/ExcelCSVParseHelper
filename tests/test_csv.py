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


@pytest.mark.parametrize("sep", [",", ";", "\t", "|", "^", "~", ":"])
def test_selected_header_drives_detection_and_workbook_mapping(tmp_path, sep):
    import csv
    from openpyxl import Workbook, load_workbook
    from ExcelCSVParseHelper import set_source, insert_data_to_excel

    source = tmp_path / "readings.csv"
    with source.open("w", encoding="utf-8-sig", newline="") as out:
        writer = csv.writer(out, delimiter=sep)
        writer.writerows([["Daily report"], ["power_meter", "V", "Ł"],
                          [f"main{sep}meter", 231, "Łódź"], ["backup", 228, "Łeba"]])
    target = tmp_path / "report.xlsx"
    book = Workbook()
    book.save(target)
    book.close()
    mapping = set_source(["V"], base_path=source, file_path=target, column_target="V",
                         prefix_letter="A", start_int=0, infer=False, header_start=1)
    assert insert_data_to_excel(target, mapping["column_insert"], "Sheet", raise_on_error=True)
    saved = load_workbook(target)
    try:
        assert list(saved.active.values) == [(231,), (228,)]
    finally:
        saved.close()


@pytest.mark.parametrize("sep", ["\t", ";", "|", "^", "~", ":"])
def test_comma_in_multiline_title_is_not_a_column_separator(sep):
    from io import StringIO

    text = f'meta{sep}"Daily\nLondon, UK"\nmeter{sep}status\nM01{sep}ALARM\n'
    frame = prepare_source(None, base_path=StringIO(text), infer=False, header_start=1)
    assert frame.to_dict("list") == {"meter": ["M01"], "status": ["ALARM"]}


@pytest.mark.parametrize(("sep", "header", "rows", "column", "keyword"), [
    (";", "id; city,state;contry;ppulation;eu_membership",
     ["1;Warsaw, MZ;PL;1860000;yes", "2;Boston, MA;US;675000;no"], "eu_membership", "no"),
    (",", "id;machine_tag,production,series,model",
     ["1;M_01,220,A,X", "2;M_02,195,B,Y"], "model", "Y"),
])
@pytest.mark.parametrize("body", ["full", "short_first", "empty"])
def test_mixed_punctuation_in_export_header(tmp_path, sep, header, rows, column, keyword, body):
    path = tmp_path / "report.csv"
    if body == "short_first":
        rows = [rows[0].rsplit(sep, 1)[0], rows[1]]
    elif body == "empty":
        rows = []
    path.write_text("\n".join([header, *rows]) + "\n", encoding="utf-8")
    frame = prepare_source(None, base_path=path)
    assert list(frame) == header.split(sep)
    assert frame.equals(prepare_source(None, base_path=path, sep=sep))
    assert scan(path, keyword, columns_by_name=[column], exact=True) == (3 if rows else -1)


@pytest.mark.parametrize("sep", [";", "\t", "|", "^", "~", ":"])
@pytest.mark.parametrize("position", range(3), ids=["first", "middle", "last"])
@pytest.mark.parametrize("label", ["Power,kW", "Power, kW"])
@pytest.mark.parametrize("title", [False, True], ids=["plain", "after-title"])
def test_comma_in_column_name(tmp_path, sep, position, label, title):
    path = tmp_path / "readings.csv"
    header = ["meter", "status"]
    header.insert(position, label)
    rows = [["M01", "OK"], ["M02", "ALARM"]]
    for row, value in zip(rows, ["12", "17"]):
        row.insert(position, value)
    text = "Daily readings\r\n" if title else ""
    text += "".join(sep.join(row) + "\r\n" for row in [header, *rows])
    path.write_bytes(text.encode("utf-8-sig"))
    options = dict(infer=False, header_start=1) if title else {}
    frame = prepare_source(None, base_path=path, **options)
    assert list(frame) == header
    assert frame.to_dict("list") == {"meter": ["M01", "M02"], label: [12, 17], "status": ["OK", "ALARM"]}
    for selector in ([position], [label], lambda name: name == label):
        assert prepare_source(selector, base_path=path, **options).equals(frame[[label]])
    if not title:
        assert sniff_delimiter(path, [",", sep]) == sep
        for selection in ({}, {"columns": [position]}, {"columns_by_name": [label]}):
            assert scan(path, "17", exact=True, **selection) == 3


def test_multiline_title_preserves_comma_when_all_records_are_short():
    from io import StringIO

    text = 'meta,"Daily\nLondon, UK"\nsite;region,status;code\nParis;FR;1\nRome;IT;2\n'
    frame = prepare_source(None, base_path=StringIO(text), infer=False, header_start=1)
    assert list(frame) == ["site;region", "status;code"]
    assert frame["site;region"].tolist() == ["Paris;FR;1", "Rome;IT;2"]


@pytest.mark.parametrize("short_rows", [0, 1, 10, 11, 9000])
@pytest.mark.parametrize("header", ["site;region,status;code", "meter;Power, kW;status", "Power,kW;meter;status"])
def test_short_comma_records_before_first_full_record(tmp_path, short_rows, header):
    path = tmp_path / "readings.csv"
    names = header.split(",")
    path.write_text(header + "\n" + "Paris;FR;1\n" * short_rows + "Rome;IT,OK;2\n", encoding="utf-8")
    frame = prepare_source(None, base_path=path)
    assert list(frame) == names
    assert frame[names[0]].tolist() == ["Paris;FR;1"] * short_rows + ["Rome;IT"]
    assert frame[names[1]].iloc[:-1].isna().all()
    assert frame[names[1]].iloc[-1] == "OK;2"
    assert prepare_source([names[1]], base_path=path).equals(frame[[names[1]]])
    assert sniff_delimiter(path, [",", ";"]) == ","
    assert scan(path, "OK;2", columns_by_name=[names[1]], exact=True) == short_rows + 2


def test_identical_all_short_comma_and_semicolon_files_have_one_default(tmp_path):
    import csv
    from io import StringIO

    comma_rows = [["site;region", "status;code"], ["Paris;FR;1"], ["Rome;IT;2"]]
    semi_rows = [["site", "region,status", "code"], ["Paris", "FR", "1"], ["Rome", "IT", "2"]]
    buffers = []
    for sep, rows in [(",", comma_rows), (";", semi_rows)]:
        buffer = StringIO(newline="")
        csv.writer(buffer, delimiter=sep).writerows(rows)
        buffers.append(buffer.getvalue())
    assert buffers[0] == buffers[1]
    path = tmp_path / "report.csv"
    path.write_bytes(buffers[0].encode())
    frame = prepare_source(None, base_path=path)
    assert list(frame) == semi_rows[0]
    assert frame["region,status"].tolist() == ["FR", "IT"]
    for selector in ([1], [frame.columns[1]], lambda name: name == frame.columns[1]):
        assert prepare_source(selector, base_path=path).equals(frame.iloc[:, [1]])
    assert prepare_source([1], base_path=path, legacy_drop=True).equals(frame.iloc[:-1, [1]])
    assert sniff_delimiter(path, [";", ","]) == ";"
    assert scan(path, "Paris", columns=[0], exact=True) == 2
    assert scan(path, "Paris", columns_by_name=["site"], exact=True) == 2
    legacy = prepare_source([1], base_path=path, sep=",")
    assert list(legacy) == ["status;code"]
    assert legacy.iloc[:, 0].isna().all()
    for sep, expected in [(",", comma_rows), (";", semi_rows)]:
        assert list(prepare_source(None, base_path=path, sep=sep)) == expected[0]
        assert scan(path, expected[1][0], delimiter=sep, columns=[0], exact=True) == 2
        assert sniff_delimiter(path, [sep]) == sep


@pytest.mark.parametrize("sep", [";", "\t", "|", "^", "~", ":"])
@pytest.mark.parametrize("short_rows", [0, 11, 9000])
@pytest.mark.parametrize("quoted", [False, True])
def test_legacy_comma_fields_survive_positional_import_and_scanning(tmp_path, sep, short_rows, quoted):
    import csv
    from ExcelCSVParseHelper import set_source

    path = tmp_path / "report.csv"
    header = [f"site{sep}station", f"reading{sep}unit{sep}flag"]
    last = f"17{sep}kW{sep}ALARM"
    site = ("South, Annex" if quoted else "South") + sep + "S02"
    with path.open("w", encoding="utf-8", newline="") as stream:
        writer = csv.writer(stream)
        writer.writerow(header)
        if short_rows:
            writer.writerows([[f"North{sep}N01{sep}OK{sep}x"]] * short_rows)
        else:
            writer.writerow([f"East{sep}E01", f"12{sep}kW{sep}OK"])
        writer.writerow([site, last])
    last_row = max(1, short_rows) + 2
    expected = prepare_source(None, base_path=path, sep=",")
    assert list(expected) == header
    assert prepare_source(None, base_path=path).equals(expected)
    # The unchanged v1.2.3 positional call must return the actual reading.
    selected = prepare_source([1], "", None, str(path))
    assert selected.equals(expected.iloc[:, [1]])
    assert selected.iloc[-1, 0] == last
    assert sniff_delimiter(path, (sep, ",")) == ","
    for selection in ({}, {"columns": [1]}, {"columns_by_name": [header[1]]}):
        assert scan(path, last, exact=True, **selection) == last_row
    cells = set_source([1], "report.xlsx", "B", False, header[1], base_path=path)["column_insert"]
    assert cells[f"B{last_row}"] == last


@pytest.mark.parametrize("legacy", [False, True])
def test_projection_and_legacy_slicing_work_after_dialect_detection(tmp_path, legacy):
    path = tmp_path / "source.csv"
    path.write_text("Daily report\nmeter;Power,kW;status\nM01;012;OK\nM02;017;ALARM\n", encoding="utf-8")
    options = dict(base_path=path, infer=False, header_start=1, legacy_drop=legacy, dtype=str)
    for selection in (None, [1], ["Power,kW"], lambda name: name.endswith("kW")):
        actual = prepare_source(selection, range_of_interest_end=2, **options)
        expected = prepare_source(selection, sep=";", range_of_interest_end=2, **options)
        assert actual.equals(expected)
        assert actual["Power,kW"].tolist() == ["012", "017"]
    # Preserve the old sequential-pop indices and the meaning of the default -1.
    shifted = prepare_source([0, 1], **options)
    assert list(shifted) == (["meter", "status"] if legacy else ["meter", "Power,kW"])
    assert len(shifted) == (1 if legacy else 2)
    if legacy:
        assert prepare_source(["0", "1"], **options).equals(shifted)
        assert list(prepare_source({0: 1, 1: 0}, **options)) == ["Power,kW", "meter"]
    dropped = prepare_source(None, columns_to_drop=["meter", "status"], white_list=False, **options)
    assert dropped.to_dict("list") == {"Power,kW": ["012", "017"]}


@pytest.mark.parametrize("legacy", [False, True])
def test_headerless_positional_reader_keeps_first_record(tmp_path, legacy):
    path = tmp_path / "source.csv"
    path.write_text("M01;12;OK\nM02;17;ALARM\n", encoding="utf-8")
    frame = prepare_source([1], "", None, str(path), None, None, True, False, None, 0, 2, legacy)
    assert frame.to_dict("list") == {1: [12, 17]}


@pytest.mark.parametrize("quoted", [False, True])
def test_default_and_restricted_scan_respect_explicit_format(tmp_path, quoted):
    path = tmp_path / "report.csv"
    header = 'meter;"Energy,kWh";status' if quoted else "meter;Energy,kWh;status"
    path.write_text(header + "\nM01;12;OK\n", encoding="utf-8")
    assert sniff_delimiter(path, (";", ",", "~")) == ";"
    assert scan(path, "12", columns=[1], exact=True) == 2
    assert scan(path, "12", columns=[1], exact=True, sniff_candidates=(";",)) == 2
    assert scan(path, "12", columns=[1], exact=True, delimiter=";") == 2
    assert scan(path, "12", columns=[1], exact=True, sniff=False) == -1


def test_unquoted_decimal_commas_can_fit_two_complete_tables(tmp_path):
    path = tmp_path / "report.csv"
    path.write_text("meter;Power,kW;status\nM01;12,5;OK\nM02;17,2;ALARM\n", encoding="utf-8")
    frame = prepare_source(None, base_path=path, sep=",")
    assert prepare_source(None, base_path=path).equals(frame)
    assert prepare_source([1], base_path=path).equals(frame.iloc[:, [1]])
    assert sniff_delimiter(path, [",", ";"]) == ","
    assert scan(path, "2;ALARM", columns=[1], exact=True) == 3
    semi = prepare_source([1], base_path=path, sep=";")
    assert semi["Power,kW"].tolist() == ["12,5", "17,2"]
    assert scan(path, "17,2", columns=[1], exact=True, delimiter=";") == 3


@pytest.mark.parametrize("label", ['power:net,kW', 'power,\nnet kW'])
def test_incidental_punctuation_and_multiline_header(tmp_path, label):
    import csv

    path = tmp_path / "report.csv"
    with path.open("w", encoding="utf-8-sig", newline="") as stream:
        csv.writer(stream, delimiter=";").writerows([[label, "meter", "status"], [15, "M01", "OK"]])
    assert prepare_source(None, base_path=path).to_dict("list") == {label: [15], "meter": ["M01"], "status": ["OK"]}
    assert sniff_delimiter(path, [":", ";", ","]) == ";"
    assert scan(path, "15", columns_by_name=[label], exact=True) == 2


@pytest.mark.parametrize("late_row, expected_sep", [
    ('M02;3;"note, with ""quotes""\nand a newline"\r\n', ";"),
    ('"M02;line one\r\nline two","OK;with ""quotes"""\r\n', ","),
])
@pytest.mark.parametrize("short_rows", [10, 8000])
def test_late_quoted_record_on_forward_only_stream(late_row, expected_sep, short_rows):
    from io import StringIO, UnsupportedOperation
    from pandas.testing import assert_frame_equal

    class ForwardOnly(StringIO):
        def seek(self, *args):
            raise UnsupportedOperation("seek")

    text = "Title\r\nid;Energy, MWh;note\r\n" + "M01;2;ok\r\n" * short_rows + late_row
    source = ForwardOnly(text)
    options = dict(infer=False, header_start=1)
    actual = prepare_source(None, base_path=source, **options)
    expected = prepare_source(None, base_path=StringIO(text), sep=expected_sep, **options)
    assert_frame_equal(actual, expected)
    assert not source.closed


@pytest.mark.parametrize("legacy", [False, True])
@pytest.mark.parametrize("multiple", [False, True])
def test_header_row_sequence_works_through_workbook_mapping(tmp_path, legacy, multiple):
    from ExcelCSVParseHelper import set_source

    path = tmp_path / "readings.csv"
    lines = ["Daily report"]
    if multiple:
        lines.extend(["location;measurement;state", "unused row"])
    lines.extend(["meter;Power,kW;status", "M01;12;OK", "M02;17;ALARM"])
    path.write_text("\n".join(lines), encoding="utf-8-sig")
    levels = [1, 3] if multiple else [1]
    label = ("measurement", "Power,kW") if multiple else "Power,kW"
    options = dict(base_path=path, infer=False, header_start=levels, legacy_drop=legacy,
                   range_of_interest_end=None)
    frame = prepare_source(None, **options)
    assert frame[label].tolist() == [12, 17]
    result = set_source(None, "report.xlsx", "A", column_target=label, start_int=0, **options)
    assert result["column_insert"] == {"A1": 12, "A2": 17}


@pytest.mark.parametrize("legacy", [False, True])
@pytest.mark.parametrize("sep", [None, ","])
@pytest.mark.parametrize("late", [False, True])
def test_comma_multiindex_keeps_short_rows_and_the_last_record(tmp_path, legacy, sep, late):
    path = tmp_path / "regions.csv"
    text = "Daily report\nsite,status\n\nsite;region,status;code\n" + "Paris;FR;1\n" * 13
    if late:
        text += "Rome;IT,OK;2\n"
    path.write_text(text, encoding="utf-8")
    frame = prepare_source(None, base_path=path, sep=sep, infer=False, header_start=[1, 2],
                           legacy_drop=legacy, range_of_interest_end=None)
    assert list(frame) == [("site", "site;region"), ("status", "status;code")]
    assert len(frame) == 13 + int(late)
    assert frame.iloc[:13, 1].isna().all()
    if late:
        assert frame.iat[-1, 1] == "OK;2"


def test_separator_in_report_title_does_not_override_late_comma_record(tmp_path):
    path = tmp_path / "report.csv"
    path.write_text("Daily;technical notes\nsite;region,status;code\n" + "Paris;FR;1\n" * 9000
                    + "Rome;IT,OK;2\n", encoding="utf-8")
    selected = prepare_source([1], base_path=path, infer=False, header_start=1)
    assert list(selected) == ["status;code"]
    assert len(selected) == 9001
    assert selected.iloc[:-1, 0].isna().all()
    assert selected.iat[-1, 0] == "OK;2"


def test_prepare_source_replays_os_pipe():
    import os

    reader, writer = os.pipe()
    with os.fdopen(reader, "r", encoding="utf-8") as stream:
        with os.fdopen(writer, "w", encoding="utf-8") as output:
            output.write("site;region,status;code\nParis;FR;1\nRome;IT,OK;2\n")
        selected = prepare_source([1], base_path=stream)

    assert list(selected) == ["status;code"]
    assert len(selected) == 2
    assert selected.iloc[:1, 0].isna().all()
    assert selected.iat[1, 0] == "OK;2"


@pytest.mark.parametrize("codec", ["plain", "gzip", "bz2", "lzma"])
@pytest.mark.parametrize("short_rows", [1, 9000])
def test_subprocess_stdout_pipe(tmp_path, codec, short_rows):
    from contextlib import contextmanager
    import subprocess
    import sys

    compression = None if codec == "plain" else pytest.importorskip(codec)
    text = "site;region,status;code\n" + "Paris;FR;1\n" * short_rows + "Rome;IT,OK;2\n"
    data = text.encode("ascii")
    payload = tmp_path / "producer-input"
    payload.write_bytes(compression.compress(data) if compression else data)
    command = [sys.executable, "-c",
               "import pathlib, sys; sys.stdout.buffer.write(pathlib.Path(sys.argv[1]).read_bytes())",
               str(payload)]

    @contextmanager
    def fresh_stdout():
        with subprocess.Popen(command, stdout=subprocess.PIPE, text=compression is None) as child:
            if compression is None:
                yield child.stdout
            else:
                with compression.open(child.stdout, "rt", encoding="ascii") as stream:
                    yield stream
        assert child.returncode == 0

    with fresh_stdout() as stream:
        selected = prepare_source([1], base_path=stream)
        assert not stream.closed
    assert list(selected) == ["status;code"]
    assert len(selected) == short_rows + 1
    assert selected.iloc[:-1, 0].isna().all()
    assert selected.iat[-1, 0] == "OK;2"

    with fresh_stdout() as stream:
        assert sniff_delimiter(stream, [",", ";"]) == ("," if short_rows == 1 else ";")
        assert stream.read() == text[65536:]


@pytest.mark.parametrize("codec", ["gzip", "bz2", "lzma"])
def test_seekable_compressed_stream_restores_offset(codec):
    from io import BytesIO

    class MemoryFile(BytesIO):
        def fileno(self):
            pytest.fail("A memory stream does not need a file descriptor")

    compression = pytest.importorskip(codec)
    text = "Notes\nsite;region,status;code\n" + "Paris;FR;1\n" * 9000 + "Rome;IT,OK;2\n"
    with compression.open(MemoryFile(compression.compress(text.encode("ascii"))), "rt",
                          encoding="ascii") as stream:
        assert stream.readline() == "Notes\n"
        start = stream.tell()
        assert sniff_delimiter(stream, [",", ";"]) == ","
        assert stream.tell() == start
        selected = prepare_source([1], base_path=stream)
        assert len(selected) == 9001
        assert selected.iloc[:-1, 0].isna().all()
        assert selected.iat[-1, 0] == "OK;2"


@pytest.mark.parametrize("seekable", [False, True])
def test_sniff_accepts_short_reads_before_eof(seekable):
    from io import StringIO, UnsupportedOperation

    class ShortReads(StringIO):
        def read(self, size=-1):
            return super().read(min(64, size) if size >= 0 else size)

        def seek(self, *args):
            if not seekable:
                raise UnsupportedOperation("seek")
            return super().seek(*args)

    data = ShortReads("notes\nsite;region,status;code\n" + "Paris;FR;1\n" * 13 + "Rome;IT,OK;2\n")
    data.readline()
    position = data.tell()
    assert sniff_delimiter(data, [";", ","]) == ","
    if seekable:
        assert data.tell() == position


def test_late_quoted_row_outweighs_two_initially_full_tables(tmp_path):
    path = tmp_path / "readings.csv.gz"
    with gzip.open(path, "wt", encoding="utf-8-sig", newline="") as stream:
        stream.write("meter;Power,kW;status\r\n" + "M01;12,5;OK\r\n" * 9000
                     + 'M02;17;"ALARM, high"\r\n')
    expected = prepare_source(None, base_path=path, sep=";")
    assert len(expected) == 9001
    assert prepare_source(None, base_path=path).equals(expected)
    assert sniff_delimiter(path, [",", ";"]) == ";"
    assert scan(path, "ALARM, high", exact=True, columns=[2]) == 9002


def test_standard_scan_and_import_share_header_fallback(tmp_path):
    path = tmp_path / "regions.csv"
    path.write_text("a;b|c\n1;2|3\n4\n5;6|7\n", encoding="utf-8")
    assert list(prepare_source(None, base_path=path)) == ["a", "b|c"]
    assert sniff_delimiter(path, [",", ";", "\t", "|", "^", "~", ":"]) == ";"
    assert scan(path, "6|7", columns=[1], exact=True) == 4


def test_extended_sniff_restores_position_and_respects_candidates(tmp_path):
    path = tmp_path / "readings.csv.gz"
    with gzip.open(path, "wt", encoding="utf-8-sig", newline="") as stream:
        stream.write("Notes\r\nmeter;Energy, MWh;unit\r\n" + "Paris;FR;1\r\n" * 8000 + "Rome;IT,OK;2\r\n")
    with gzip.open(path, "rt", encoding="utf-8-sig", newline="") as stream:
        stream.readline()
        start = stream.tell()
        assert sniff_delimiter(stream, iter([";", ","])) == ","
        assert stream.tell() == start
        assert sniff_delimiter(stream, [";"]) == ";"
        assert stream.tell() == start
    expected = prepare_source(None, base_path=path, sep=",", infer=False, header_start=1)
    assert prepare_source(None, base_path=path, infer=False, header_start=1).equals(expected)


def test_standalone_sniff_keeps_its_forward_only_read_limit():
    from io import StringIO, UnsupportedOperation

    class ForwardOnly(StringIO):
        def seek(self, *args):
            raise UnsupportedOperation("seek")

    source = ForwardOnly("Energy, MWh;meter;status\n" + "12;M01;OK\n" * 9000)
    assert sniff_delimiter(source, [",", ";"]) == ";"
    assert source.tell() == 65536


@pytest.mark.parametrize("names", [
    ["Energy, MWh", "meter"],
    ["site", " meter", " Energy, MWh", " status"],
    ["meter", "Power, mean, kW", "status"],
])
def test_header_tie_uses_the_label_and_accepts_a_short_data_row(names):
    from io import StringIO

    text = ";".join(names) + "\nshort\n" + ";".join(str(i) for i in range(len(names))) + "\n"
    actual = prepare_source(None, base_path=StringIO(text))
    expected = prepare_source(None, base_path=StringIO(text), sep=";")
    assert list(actual) == names
    assert actual.equals(expected)


@pytest.mark.parametrize("text", [
    "id; city,state;country;population;eu_member\nM01,OK\nM02,ALARM\n",
    "id;tag;a;b;c,status\nM01;unit;a;b;c,OK\nM02;unit;a;b;c\n",
    '"id;tag;a;b;c",status\n"M01;unit;a;b;c",OK\n',
])
def test_header_punctuation_cannot_outvote_comma_data_or_quoted_fields(tmp_path, text):
    path = tmp_path / "report.csv"
    path.write_text(text, encoding="utf-8")
    actual = prepare_source(None, base_path=path)
    assert actual.equals(prepare_source(None, base_path=path, sep=","))


def test_explicit_comma_overrides_wider_semicolon_header(tmp_path):
    path = tmp_path / "report.csv"
    text = "id;city,state;country;population;eu_member\n1;Warsaw,PL;PL;100;yes\n"
    path.write_text(text, encoding="utf-8")
    frame = prepare_source(None, base_path=path, sep=",")
    assert frame.to_dict("list") == {"id;city": ["1;Warsaw"], "state;country;population;eu_member": ["PL;PL;100;yes"]}
    assert scan(path, "1;Warsaw", delimiter=",", columns_by_name=["id;city"], exact=True) == 2
    assert sniff_delimiter(path, [","]) == ","


@pytest.mark.parametrize("sep", [",", "\t", ";", "|", "^", "~", ":"])
def test_plain_export_auto_detects_columns_and_numeric_values(sep):
    from io import StringIO

    text = (f"meter_id{sep}count{sep}price\r\n"
            f"M01{sep}0{sep}17.25\r\nM02{sep}3{sep}-2.50\r\n")
    frame = prepare_source(None, base_path=StringIO(text))
    assert frame.to_dict("list") == {
        "meter_id": ["M01", "M02"], "count": [0, 3], "price": [17.25, -2.5],
    }


@pytest.mark.parametrize("sep", [";", "\t", "|", "^", "~", ":"])
@pytest.mark.parametrize("preamble", [False, True])
def test_csv_header_contains_a_comma_in_a_field_name(sep, preamble):
    import csv
    from io import StringIO

    rows = [["meter", "status", "Site, region"], ["M01", "OK", "Łódź, PL"],
            ["M02", "ALARM", 'unit "V"'], ["M03", "OK", "south"]]
    source = StringIO()
    writer = csv.writer(source, delimiter=sep)
    if preamble:
        writer.writerow(["meta", "daily"])
    writer.writerows(rows)
    source.seek(0)
    frame = prepare_source(None, base_path=source, infer=False, header_start=int(preamble))
    assert list(frame) == rows[0]
    assert frame.values.tolist() == rows[1:]


@pytest.mark.parametrize("sep", [";", "\t", "|", "^", "~", ":"])
@pytest.mark.parametrize("short", [True, False])
def test_comma_csv_with_repeated_punctuation_in_a_field(sep, short):
    from io import StringIO

    last = f"Łódź{sep}PL" if short else f'Łódź{sep}PL,"ALARM, high"'
    text = f"site{sep}region,status\nParis{sep}FR,OK\n{last}\n"
    frame = prepare_source(None, base_path=StringIO(text))
    assert list(frame) == [f"site{sep}region", "status"]
    assert frame.fillna("").values.tolist() == [
        [f"Paris{sep}FR", "OK"], [f"Łódź{sep}PL", "" if short else "ALARM, high"],
    ]


def test_identical_bytes_can_also_be_read_as_semicolon_with_explicit_separator():
    from io import StringIO

    text = "site;region,status\nParis;FR,OK\nŁódź;PL\n"
    frame = prepare_source(None, base_path=StringIO(text), sep=";")
    assert frame.to_dict("list") == {"site": ["Paris", "Łódź"], "region,status": ["FR,OK", "PL"]}


@pytest.mark.parametrize("sep", [";", "\t", ":"])
def test_selected_header_uses_metadata_when_two_separators_fit_the_table(sep):
    from io import StringIO

    text = (f'meta{sep}"Daily\nLondon, UK"\n'
            f'meter{sep}status{sep}Site, region\nM01{sep}ALARM{sep}Paris, FR\n')
    frame = prepare_source(None, base_path=StringIO(text), infer=False, header_start=1)
    assert frame.to_dict("list") == {"meter": ["M01"], "status": ["ALARM"],
                                      "Site, region": ["Paris, FR"]}


@pytest.mark.parametrize("body", ["", "M01\n", "M01\tLondon, UK\n"])
def test_multiline_title_with_ambiguous_or_missing_data(body):
    from io import StringIO
    from pandas.testing import assert_frame_equal

    text = 'meta\t"Daily\nLondon, UK"\nmeter\tstatus\n' + body
    frame = prepare_source(None, base_path=StringIO(text), infer=False, header_start=1)
    expected = prepare_source(None, base_path=StringIO(text), infer=False, header_start=1, sep="\t")
    assert list(frame) == ["meter", "status"]
    assert_frame_equal(frame, expected)


@pytest.mark.parametrize("sep", [";", ":"])
def test_explicit_header_after_long_preamble_on_forward_only_stream(sep):
    from io import StringIO, UnsupportedOperation

    class ForwardOnly(StringIO):
        def seek(self, *args):
            raise UnsupportedOperation("seek")

    rows = "".join(f"A;{i}\n" for i in range(50))
    source = ForwardOnly(("title " + "x" * 2048 + "\n") * 40
                         + ('\nmeta;"two\nlines"\nitem;value\n' + rows).replace(";", sep))
    frame = prepare_source(None, base_path=source, infer=False, header_start=41)
    assert frame.to_dict("list") == {"item": ["A"] * 50, "value": list(range(50))}
    assert not source.closed


@pytest.mark.parametrize("sep", [";", "\t", "|", "^", "~"])
@pytest.mark.parametrize("compressed", [False, True])
def test_auto_scan_finds_alarm_after_short_record(tmp_path, sep, compressed):
    import csv

    path = tmp_path / ("meters.csv.gz" if compressed else "meters.csv")
    opener = gzip.open if compressed else open
    with opener(path, "wt", encoding="utf-8-sig", newline="") as out:
        writer = csv.writer(out, delimiter=sep)
        writer.writerows([["meter", "status"], ["M01", "OK"], ["M02"],
                          ["M03", "ALARM"]])
    for columns in ({"columns": [1]}, {"columns_by_name": ["status"]}):
        assert scan(path, "ALARM", exact=True, **columns) == 4
        assert scan(path, "MISSING", exact=True, **columns) == -1


def test_ragged_sniff_respects_candidates_and_restores_position():
    from io import StringIO

    source = StringIO("skip\nmeter:status\nM01:OK\nM02\nM03:ALARM\n")
    source.readline()
    pos = source.tell()
    assert sniff_delimiter(source, [",", ";"]) is None
    assert source.tell() == pos
    assert sniff_delimiter(source, iter([":"])) == ":"
    assert source.tell() == pos


def test_ragged_sniff_leaves_ambiguous_format_undecided():
    from io import StringIO

    source = StringIO("a;b|c\n1;2|3\n4\n5;6|7\n")
    assert sniff_delimiter(source, [";", "|"]) is None


@pytest.mark.parametrize("legacy", [False, True])
def test_csv_infinity_spelling_survives_workbook_when_requested(tmp_path, legacy):
    from openpyxl import Workbook, load_workbook
    from ExcelCSVParseHelper import set_source, insert_data_to_excel

    source = tmp_path / "readings.csv"
    source.write_text("power;meter\n-3;10\n-INF;20\n+Infinity;30\n", encoding="utf-8")
    options = dict(base_path=source, sep=";", legacy_drop=legacy)
    inferred = prepare_source(None, white_list=False, columns_to_drop=[], **options)
    assert inferred["power"].tolist() == [-3, -float("inf"), float("inf")]
    target = tmp_path / "report.xlsx"
    book = Workbook()
    book.save(target)
    book.close()
    mapping = set_source(None, white_list=False, columns_to_drop=[], file_path=target,
                         prefix_letter="A", start_int=0, column_target="power",
                         dtype={"power": str}, **options)
    assert insert_data_to_excel(target, mapping["column_insert"], "Sheet", raise_on_error=True)
    saved = load_workbook(target)
    try:
        assert list(saved.active.values) == [(-3,), ("-INF",), ("+Infinity",)]
    finally:
        saved.close()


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
