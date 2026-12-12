import gzip
from pathlib import Path
import pytest
from ExcelCSVParseHelper import prepare_source, sniff_delimiter, tag_scanner_csv_helper_v5 as scan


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
