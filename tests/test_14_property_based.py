"""Property-based tests using Hypothesis."""

from __future__ import annotations

import datetime as dt
import io
import math

import pytest
from hypothesis import HealthCheck, given, settings
from hypothesis import strategies as st

import ropenpyxl as rp
from ropenpyxl import utils
from ropenpyxl.styles import Format, style_from_spec

COMMON = settings(
    max_examples=30,
    deadline=None,
    suppress_health_check=[HealthCheck.too_slow],
)


@given(col=st.integers(min_value=1, max_value=16_384))
@COMMON
def test_column_letter_index_roundtrip(col: int) -> None:
    letter = utils.get_column_letter(col)
    assert utils.column_index_from_string(letter) == col
    assert utils.column_index_from_string(letter.lower()) == col
    assert utils.column_index_from_string(f"${letter}") == col


@given(
    row=st.integers(min_value=1, max_value=1_048_576),
    col=st.integers(min_value=1, max_value=16_384),
)
@COMMON
def test_cell_coordinate_roundtrip(row: int, col: int) -> None:
    coord = f"{utils.get_column_letter(col)}{row}"
    assert utils.coordinate_to_tuple(coord) == (row, col)
    assert utils.coordinate_to_tuple(f"${utils.get_column_letter(col)}${row}") == (row, col)
    assert utils.parse_range(coord) == (row, col, row, col)
    assert utils.cell_name(row - 1, col - 1) == coord


@given(
    r1=st.integers(min_value=1, max_value=100_000),
    r2=st.integers(min_value=1, max_value=100_000),
    c1=st.integers(min_value=1, max_value=16_384),
    c2=st.integers(min_value=1, max_value=16_384),
)
@COMMON
def test_range_roundtrip_and_normalisation(r1: int, r2: int, c1: int, c2: int) -> None:
    top, bottom = sorted((r1, r2))
    left, right = sorted((c1, c2))
    text = utils.range_to_string(top, left, bottom, right)
    assert utils.parse_range(text) == (top, left, bottom, right)
    reversed_text = (
        f"{utils.get_column_letter(right)}{bottom}:{utils.get_column_letter(left)}{top}"
    )
    assert utils.parse_range(reversed_text) == (top, left, bottom, right)
    assert utils.range_boundaries(text) == (left, top, right, bottom)


@given(r=st.integers(0, 255), g=st.integers(0, 255), b=st.integers(0, 255))
@COMMON
def test_color_normalisation_forms(r: int, g: int, b: int) -> None:
    compact = f"{r:02x}{g:02x}{b:02x}"
    expected = ("FF" + compact).upper()
    assert utils.normalize_color(compact) == expected
    assert utils.normalize_color("#" + compact) == expected
    assert utils.normalize_color("0x" + compact) == expected
    assert utils.normalize_color(expected) == expected
    assert utils.normalize_color("#" + expected) == expected


@st.composite
def format_properties(draw):
    props: dict = {}
    if draw(st.booleans()):
        props["bold"] = draw(st.booleans())
    if draw(st.booleans()):
        props["italic"] = draw(st.booleans())
    if draw(st.booleans()):
        props["underline"] = draw(st.sampled_from([None, "single", "double", "singleAccounting", "doubleAccounting"]))
    if draw(st.booleans()):
        props["font_color"] = draw(st.sampled_from(["red", "#123456", "00FF00", "80112233"]))
    if draw(st.booleans()):
        props["font_name"] = draw(st.sampled_from(["Arial", "Calibri", "Courier New"]))
    if draw(st.booleans()):
        props["font_size"] = draw(st.sampled_from([8, 10.5, 11, 14, 24]))
    if draw(st.booleans()):
        props["num_format"] = draw(st.sampled_from(["#,##0.00", "0.00%", "yyyy-mm-dd", "@", "General"]))
    if draw(st.booleans()):
        props["pattern"] = draw(st.sampled_from([1, 2, 17, "solid", "darkGrid", "lightTrellis"]))
    if draw(st.booleans()):
        props["bg_color"] = draw(st.sampled_from(["yellow", "#DDEEFF", "112233"]))
    if draw(st.booleans()):
        props["fg_color"] = draw(st.sampled_from(["blue", "#FF00FF", "FFFFFF"]))
    if draw(st.booleans()):
        props["border"] = draw(st.sampled_from([1, 2, "thin", "dashed", "double", "hair"]))
    if draw(st.booleans()):
        props["border_color"] = draw(st.sampled_from(["red", "blue", "#445566"]))
    if draw(st.booleans()):
        props["align"] = draw(st.sampled_from(["left", "center", "right", "justify"]))
    if draw(st.booleans()):
        props["valign"] = draw(st.sampled_from(["top", "vcenter", "bottom"]))
    if draw(st.booleans()):
        props["text_wrap"] = draw(st.booleans())
    if draw(st.booleans()):
        props["rotation"] = draw(st.sampled_from([-90, -45, 0, 30, 90, 270]))
    if draw(st.booleans()):
        props["indent"] = draw(st.integers(0, 5))
    if draw(st.booleans()):
        props["shrink"] = draw(st.booleans())
    if draw(st.booleans()):
        props["locked"] = draw(st.booleans())
    if draw(st.booleans()):
        props["hidden"] = draw(st.booleans())
    return props


@given(props=format_properties())
@COMMON
def test_format_spec_roundtrips_through_style_objects(props: dict) -> None:
    fmt = Format(props)
    spec = fmt.to_spec()
    rebuilt = style_from_spec(spec)
    assert rebuilt.to_spec() == spec
    assert Format(spec).key() == fmt.key()


@st.composite
def cell_values(draw):
    kind = draw(st.sampled_from(["text", "int", "float", "bool"]))
    if kind == "text":
        return draw(st.text(alphabet=st.characters(min_codepoint=32, max_codepoint=0x1F600), min_size=1, max_size=40))
    if kind == "int":
        return draw(st.integers(min_value=-(2**53), max_value=2**53))
    if kind == "float":
        return draw(st.floats(allow_nan=False, allow_infinity=False, min_value=-1e12, max_value=1e12))
    return draw(st.booleans())


@given(values=st.lists(cell_values(), min_size=1, max_size=25))
@COMMON
def test_cell_value_roundtrip_through_write_only(values: list) -> None:
    wb = rp.Workbook(write_only=True)
    ws = wb.add_worksheet("S")
    for index, value in enumerate(values):
        if isinstance(value, str):
            # Strings beginning with "=" are formula-like in write(); the
            # literal value path is write_string().
            ws.write_string(0, index, value)
        else:
            ws.write(0, index, value)
    data = wb.to_bytes()
    with rp.load_workbook(data, read_only=True) as ro:
        row = next(ro["S"].iter_rows(values_only=True))
    assert len(row) == len(values)
    for expected, actual in zip(values, row):
        if isinstance(expected, float) and not isinstance(expected, bool):
            assert isinstance(actual, (int, float))
            assert math.isclose(actual, expected, rel_tol=1e-12, abs_tol=1e-12)
        elif isinstance(expected, int) and not isinstance(expected, bool) and abs(expected) > 1e15:
            assert actual == pytest.approx(expected)
        else:
            assert actual == expected


@st.composite
def datetimes_naive(draw):
    year = draw(st.integers(1950, 2099))
    month = draw(st.integers(1, 12))
    day = draw(st.integers(1, 28))
    hour = draw(st.integers(0, 23))
    minute = draw(st.integers(0, 59))
    second = draw(st.integers(0, 59))
    return dt.datetime(year, month, day, hour, minute, second)


@given(moment=datetimes_naive(), offset_days=st.integers(-365, 365))
@COMMON
def test_datetime_and_duration_roundtrip(moment: dt.datetime, offset_days: int) -> None:
    wb = rp.Workbook(write_only=True)
    ws = wb.add_worksheet("S")
    ws.write(0, 0, moment)
    ws.write(0, 1, moment.date())
    ws.write(0, 2, moment.time())
    delta = dt.timedelta(days=offset_days, hours=1, minutes=30)
    ws.write(0, 3, delta)
    data = wb.to_bytes()
    with rp.load_workbook(data, read_only=True) as ro:
        row = next(ro["S"].iter_rows(values_only=True))
    assert row[0] == moment
    assert row[1] == dt.datetime(moment.year, moment.month, moment.day)
    assert row[2] == moment.time()
    assert row[3] == delta


@given(
    count=st.integers(1, 12),
    ids=st.lists(st.integers(0, 100_000), min_size=12, max_size=12, unique=True),
    flags=st.lists(st.booleans(), min_size=12, max_size=12),
    labels=st.lists(
        st.one_of(st.none(), st.text(alphabet="abcXYZ 123", min_size=1, max_size=10)),
        min_size=12,
        max_size=12,
    ),
)
@COMMON
def test_records_roundtrip(count: int, ids: list[int], flags: list[bool], labels: list) -> None:
    records = [
        {"id": ids[i], "flag": flags[i], "label": labels[i], "missing": None}
        for i in range(count)
    ]
    data = rp.write_records(records)
    back = rp.read_records(data)
    assert len(back) == count
    for expected, actual in zip(records, back):
        assert actual["id"] == expected["id"]
        assert actual["flag"] is expected["flag"]
        assert actual["label"] == expected["label"]
        assert actual["missing"] is None


@given(
    title=st.from_regex(r"[A-Za-z_][A-Za-z0-9_]{0,20}", fullmatch=True),
    text=st.text(alphabet="abcXYZ 123", min_size=1, max_size=20),
)
@COMMON
def test_sheet_title_and_text_roundtrip(title: str, text: str) -> None:
    wb = rp.Workbook(write_only=True)
    ws = wb.add_worksheet(title)
    ws.append([title, text])
    data = wb.to_bytes()
    with rp.load_workbook(data, read_only=True) as ro:
        assert ro.sheetnames == [title]
        rows = list(ro[title].values)
    assert rows == [(title, text)]
