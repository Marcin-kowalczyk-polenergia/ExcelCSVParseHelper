import pytest

from ExcelCSVParseHelper import build_dict, prepare_cells


@pytest.mark.parametrize("options", [{}, {"standalone": False}])
def test_original_chain(options):
    values = [0, 12]
    keys = prepare_cells("B", len(values), 0)
    assert build_dict(keys, values, "MW", True, **options) == {
        "B1": "MW", "B2": 0, "B3": 12
    }
    assert values == ["MW", 0, 12]


def test_standalone_is_keyword_only():
    with pytest.raises(TypeError):
        build_dict(["A1"], [1], None, False, True)


@pytest.mark.parametrize("keys, values, include_header, expected", [
    ([], [], False, {}),
    (["A1"], [], True, {"A1": "MW"}),
    (["A1", "B2"], [0, 12], False, {"A1": 0, "B2": 12}),
    (["A1", "B2"], [0], True, {"A1": "MW", "B2": 0}),
])
def test_exact_keys(keys, values, include_header, expected):
    original = values.copy()
    assert build_dict(keys, values, "MW", include_header, standalone=True) == expected
    assert values == original


@pytest.mark.parametrize("keys", [["A1"], ["A1", "A2", "A3"], ["A1", "A1"]])
def test_invalid_standalone_keys(keys):
    values = [0]
    with pytest.raises(ValueError):
        build_dict(keys, values, "MW", True, standalone=True)
    assert values == [0]
