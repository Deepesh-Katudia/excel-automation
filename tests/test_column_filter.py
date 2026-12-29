import pandas as pd
import pytest

from column_filter import filter_columns, norm


def frame(*rows):
    return pd.DataFrame([list(row) for row in rows])


@pytest.mark.parametrize(
    "raw, expected",
    [(" Qty ", "qty"), ("PART_NO", "part no"), ("part-no", "part no"), ("#", ""), (None, "")],
)
def test_norm(raw, expected):
    assert norm(raw) == expected


def test_finds_header_below_title_rows():
    result = filter_columns(frame(["Report", "", ""], ["NAME", "X", "QTY"], ["a", "b", "1"]), ["name", "qty"])
    assert result.columns.tolist() == ["NAME", "QTY"]
    assert result.values.tolist() == [["a", "1"]]


def test_repeated_header_keeps_each_column_once():
    result = filter_columns(frame(["QTY", "NAME", "QTY"], ["1", "a", "2"]), ["qty", "name"])
    assert result.columns.tolist() == ["QTY", "NAME", "QTY"]
    assert result.values.tolist() == [["1", "a", "2"]]


def test_symbol_only_allowed_column_does_not_match_blank_headers():
    result = filter_columns(frame(["", "NAME", ""], ["x", "a", "y"]), ["", "name"])
    assert result.columns.tolist() == ["NAME"]


def test_no_matching_columns_is_an_error():
    with pytest.raises(ValueError, match="matching"):
        filter_columns(frame(["A", "B"], ["1", "2"]), ["name"])
