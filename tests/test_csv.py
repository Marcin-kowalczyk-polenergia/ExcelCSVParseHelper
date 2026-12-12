import gzip
import pytest
from ExcelCSVParseHelper import tag_scanner_csv_helper_v5 as scan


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
