"""Tests for the public API surface, coordinate utilities and color parsing."""

from __future__ import annotations

import pytest

import ropenpyxl as rp
from ropenpyxl import utils


# ---------------------------------------------------------------------------
# API surface
# ---------------------------------------------------------------------------


def test_version_is_exposed_consistently() -> None:
    assert rp.__version__ == "1.0.0"
    assert rp.engine_version() == rp.__version__
    assert rp._core.__version__ == rp.__version__


def test_all_declared_exports_resolve() -> None:
    missing = [name for name in rp.__all__ if not hasattr(rp, name)]
    assert missing == []


@pytest.mark.parametrize(
    "name",
    [
        "Workbook",
        "Worksheet",
        "WriteOnlyWorksheet",
        "Cell",
        "CellRange",
        "ReadOnlyWorkbook",
        "ReadOnlyWorksheet",
        "ReadOnlyCell",
        "load_workbook",
        "copy_workbook",
        "read_records",
        "write_records",
        "read_dataframe",
        "write_dataframe",
        "iter_excel",
        "read_excel",
        "write_excel",
        "DocumentProperties",
        "Font",
        "PatternFill",
        "Border",
        "Side",
        "Alignment",
        "Protection",
        "Format",
        "Color",
        "StyleBundle",
        "get_column_letter",
        "column_index_from_string",
        "coordinate_from_string",
        "coordinate_to_tuple",
        "get_column_interval",
        "range_boundaries",
        "parse_range",
        "range_to_string",
        "cell_name",
        "xl_range",
        "xl_rows",
        "quote_sheetname",
        "normalize_color",
        "engine_version",
    ],
)
def test_expected_public_symbol(name: str) -> None:
    assert hasattr(rp, name), f"ropenpyxl.{name} is missing"


def test_limits_constants() -> None:
    assert rp.MAX_ROW == 1_048_576
    assert rp.MAX_COLUMN == 16_384
    assert rp.utils.MAX_ROW == 1_048_576
    assert rp.utils.MAX_COL == 16_384


def test_native_helpers_are_exported() -> None:
    assert rp._core.column_letter(0) == "A"
    assert rp._core.column_letter(16383) == "XFD"
    assert rp._core.cell_name(0, 0) == "A1"
    assert rp._core.range_name(0, 0, 1, 1) == "A1:B2"


# ---------------------------------------------------------------------------
# Column helpers
# ---------------------------------------------------------------------------


@pytest.mark.parametrize(
    ("index", "letter"),
    [
        (1, "A"),
        (2, "B"),
        (26, "Z"),
        (27, "AA"),
        (28, "AB"),
        (52, "AZ"),
        (53, "BA"),
        (702, "ZZ"),
        (703, "AAA"),
        (16384, "XFD"),
    ],
)
def test_get_column_letter(index: int, letter: str) -> None:
    assert utils.get_column_letter(index) == letter


@pytest.mark.parametrize("bad", [0, -1, 16385, True, 1.5, "1"])
def test_get_column_letter_rejects_invalid(bad) -> None:
    with pytest.raises((ValueError, TypeError)):
        utils.get_column_letter(bad)


@pytest.mark.parametrize(
    ("letters", "index"),
    [("A", 1), ("z", 26), ("AA", 27), ("ab", 28), ("$C", 3), ("XFD", 16384)],
)
def test_column_index_from_string(letters: str, index: int) -> None:
    assert utils.column_index_from_string(letters) == index


@pytest.mark.parametrize("bad", ["", "1", "A1", "AAAA", "A B", "$"])
def test_column_index_from_string_rejects_invalid(bad: str) -> None:
    with pytest.raises(ValueError):
        utils.column_index_from_string(bad)


def test_column_index_requires_string() -> None:
    with pytest.raises(TypeError):
        utils.column_index_from_string(1)  # type: ignore[arg-type]


@pytest.mark.parametrize(
    ("coord", "expected"),
    [("A1", ("A", 1)), ("$C$4", ("C", 4)), ("xfd1048576", ("XFD", 1_048_576))],
)
def test_coordinate_from_string(coord: str, expected: tuple[str, int]) -> None:
    assert utils.coordinate_from_string(coord) == expected


@pytest.mark.parametrize("bad", ["A0", "A1048577", "1A", "", "A", "XFE1"])
def test_coordinate_from_string_rejects_invalid(bad: str) -> None:
    with pytest.raises(ValueError):
        utils.coordinate_from_string(bad)


def test_coordinate_from_string_requires_string() -> None:
    with pytest.raises(TypeError):
        utils.coordinate_from_string(12)  # type: ignore[arg-type]


@pytest.mark.parametrize(
    ("coord", "expected"),
    [("A1", (1, 1)), ("$C$4", (4, 3)), ("XFD1048576", (1_048_576, 16_384))],
)
def test_coordinate_to_tuple(coord: str, expected: tuple[int, int]) -> None:
    assert utils.coordinate_to_tuple(coord) == expected


@pytest.mark.parametrize(
    ("value", "expected"),
    [
        ("Sheet", "Sheet"),
        ("My Sheet", "'My Sheet'"),
        ("O'Brien", "'O''Brien'"),
        ("A1", "'A1'"),
        ("Sales_2025", "Sales_2025"),
        ("", "''"),
    ],
)
def test_quote_sheetname(value: str, expected: str) -> None:
    assert utils.quote_sheetname(value) == expected


def test_quote_sheetname_requires_string() -> None:
    with pytest.raises(TypeError):
        utils.quote_sheetname(123)  # type: ignore[arg-type]


# ---------------------------------------------------------------------------
# Range helpers
# ---------------------------------------------------------------------------


@pytest.mark.parametrize(
    ("text", "expected"),
    [
        ("A1", (1, 1, 1, 1)),
        ("B2:D5", (2, 2, 5, 4)),
        ("D5:B2", (2, 2, 5, 4)),
        ("$A$1:$C$3", (1, 1, 3, 3)),
        ("Sheet1!A1:B2", (1, 1, 2, 2)),
        ("'My Sheet'!$B$2", (2, 2, 2, 2)),
    ],
)
def test_parse_range(text: str, expected: tuple[int, int, int, int]) -> None:
    assert utils.parse_range(text) == expected


@pytest.mark.parametrize("bad", ["", ":", "A1:", ":B2", "A0:B2", "A1:B0", "foo"])
def test_parse_range_rejects_invalid(bad: str) -> None:
    with pytest.raises(ValueError):
        utils.parse_range(bad)


def test_range_boundaries_is_openpyxl_compatible() -> None:
    assert utils.range_boundaries("B2:D5") == (2, 2, 4, 5)


def test_range_to_string() -> None:
    assert utils.range_to_string(1, 1, 1, 1) == "A1:A1"
    assert utils.range_to_string(2, 2, 5, 4) == "B2:D5"


@pytest.mark.parametrize(
    "args",
    [(0, 1, 1, 1), (-1, 1, 1, 1), (2, 1, 1, 1), (1, 2, 1, 1)],
)
def test_range_to_string_rejects_invalid(args) -> None:
    with pytest.raises(ValueError):
        utils.range_to_string(*args)


def test_cell_name_helper() -> None:
    assert utils.cell_name(0, 0) == "A1"
    assert utils.cell_name(2, 3) == "D3"
    with pytest.raises(ValueError):
        utils.cell_name(-1, 0)


def test_xl_range_and_rows() -> None:
    assert utils.xl_range(0, 9, 0, 3) == "A1:D10"
    assert utils.xl_range(5, 2, 2, 0) == "A3:C6"
    assert utils.xl_rows(5) == "$1:$5"
    with pytest.raises(ValueError):
        utils.xl_rows(0)
    with pytest.raises(ValueError):
        utils.xl_range(-1, 0, 0, 0)


@pytest.mark.parametrize(
    ("start", "end", "expected"),
    [
        ("A", "D", ["A", "B", "C", "D"]),
        (1, 3, ["A", "B", "C"]),
        ("Z", "AB", ["Z", "AA", "AB"]),
        ("D", "A", []),
    ],
)
def test_get_column_interval(start, end, expected: list[str]) -> None:
    assert utils.get_column_interval(start, end) == expected


def test_get_column_interval_out_of_bounds() -> None:
    with pytest.raises(ValueError):
        utils.get_column_interval(0, 2)
    with pytest.raises(ValueError):
        utils.get_column_interval("XFD", "XFE")


# ---------------------------------------------------------------------------
# Colors
# ---------------------------------------------------------------------------


@pytest.mark.parametrize(
    ("value", "expected"),
    [
        (None, None),
        ("", None),
        ("   ", None),
        ("FF0000", "FFFF0000"),
        ("#ff0000", "FFFF0000"),
        ("00FF00", "FF00FF00"),
        ("#abc", "FFAABBCC"),
        ("80112233", "80112233"),
        ("#80112233", "80112233"),
        ("red", "FFFF0000"),
        ("Blue", "FF0000FF"),
        ("orange", "FFFFA500"),
        (rp.Color("FF00FF00"), "FF00FF00"),
    ],
)
def test_normalize_color(value, expected) -> None:
    assert utils.normalize_color(value) == expected


@pytest.mark.parametrize("bad", ["#12345", "gggggg", "rgb(1,2,3)", "theme:1", "indexed:2", 12345, object()])
def test_normalize_color_rejects_invalid(bad) -> None:
    with pytest.raises((ValueError, TypeError)):
        utils.normalize_color(bad)


def test_normalize_color_reads_rgb_attribute() -> None:
    class FakeColor:
        rgb = "FF00AAFF"

    assert utils.normalize_color(FakeColor()) == "FF00AAFF"


def test_color_class_behaviour() -> None:
    color = rp.Color("FF112233")
    assert color.rgb == "FF112233"
    assert color == rp.Color("#112233")
    assert color == "112233"
    assert str(color) == "FF112233"
    assert bool(color) is True
    assert bool(rp.Color()) is False
    assert hash(color) == hash(rp.Color("112233"))
    assert repr(color) == "Color(rgb='FF112233')"


def test_color_none_defaults() -> None:
    color = rp.Color()
    assert color.rgb is None
    assert color.type == "auto"
    assert color != "FF000000"
