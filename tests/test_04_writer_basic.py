"""Editable workbook and worksheet behaviour tests."""

from __future__ import annotations

import datetime as dt
import decimal
import io
from pathlib import Path

import openpyxl
import pytest

import ropenpyxl as rp
from ropenpyxl.worksheet import CellRange


def _bytes(wb: rp.Workbook) -> bytes:
    return wb.to_bytes()


def _rows(data: bytes, sheet: str | None = None, *, data_only: bool = False):
    with rp.load_workbook(data, read_only=True, data_only=data_only) as ro:
        target = ro[sheet] if sheet is not None else ro.worksheets[0]
        return list(target.iter_rows(values_only=True))


# ---------------------------------------------------------------------------
# Workbook construction and sheet management
# ---------------------------------------------------------------------------


def test_new_workbook_defaults() -> None:
    wb = rp.Workbook()
    assert wb.sheetnames == ["Sheet"]
    assert wb.write_only is False
    assert wb.loaded is False
    assert wb.memory_mode == "standard"
    assert wb.active is wb["Sheet"]
    assert wb.worksheets == wb.sheets
    assert len(wb) == 1
    assert list(wb) == wb.worksheets
    assert wb.index(wb["Sheet"]) == 0
    assert "sheet" in wb
    assert wb["SHEET"] is wb["Sheet"]
    assert isinstance(wb.add_format({"bold": True}), rp.Format)
    assert isinstance(wb.properties, rp.DocumentProperties)
    assert isinstance(wb.defined_names, dict)


def test_create_sheet_and_default_names() -> None:
    wb = rp.Workbook()
    first = wb.create_sheet("Data")
    second = wb.create_sheet()
    third = wb.create_sheet()
    assert wb.sheetnames == ["Sheet", "Data", "Sheet1", "Sheet2"]
    assert first.title == "Data"
    assert second.title == "Sheet1"
    assert third.title == "Sheet2"
    added = wb.add_worksheet("More")
    assert added.title == "More"
    assert wb.add_worksheet("Another").title == "Another"


def test_create_sheet_at_index_and_active_adjustment() -> None:
    wb = rp.Workbook()
    wb.create_sheet("Middle", 0)
    assert wb.sheetnames == ["Middle", "Sheet"]
    assert wb.active.title == "Sheet"
    wb.create_sheet("Last", 2)
    assert wb.sheetnames == ["Middle", "Sheet", "Last"]
    # list.insert semantics: an index beyond the end appends (openpyxl-compatible)
    assert wb.create_sheet("Far", 99).title == "Far"
    assert wb.sheetnames[-1] == "Far"
    with pytest.raises(TypeError):
        wb.create_sheet("Bad", "0")  # type: ignore[arg-type]


def test_duplicate_sheet_title_rejected_case_insensitively() -> None:
    wb = rp.Workbook()
    wb.create_sheet("Sales")
    with pytest.raises(ValueError, match="already in use"):
        wb.create_sheet("sales")
    with pytest.raises(ValueError, match="already in use"):
        wb.create_sheet("SALES")


@pytest.mark.parametrize(
    "bad_title",
    ["", "x" * 32, "Bad[Name]", "Bad:Name", "Bad*Name", "Bad?Name", "Bad/Name", "Bad\\Name", "'quoted'"],
)
def test_invalid_sheet_titles_rejected(bad_title: str) -> None:
    wb = rp.Workbook()
    with pytest.raises(ValueError):
        wb.create_sheet(bad_title)


def test_sheet_title_must_be_string() -> None:
    wb = rp.Workbook()
    with pytest.raises(TypeError):
        wb.create_sheet(123)  # type: ignore[arg-type]


def test_valid_edge_sheet_titles() -> None:
    wb = rp.Workbook()
    wb.create_sheet("Bảng_Doanh Số 2025")
    wb.create_sheet("A" * 31)
    wb.create_sheet("O'Brien's Data")
    assert wb.sheetnames[1:] == ["Bảng_Doanh Số 2025", "A" * 31, "O'Brien's Data"]


def test_rename_sheet_and_errors() -> None:
    wb = rp.Workbook()
    ws = wb.active
    ws.title = "Renamed"
    assert ws.title == "Renamed"
    assert ws.name == "Renamed"
    wb.create_sheet("Other")
    with pytest.raises(ValueError, match="already in use"):
        ws.title = "Other"
    with pytest.raises(ValueError):
        ws.title = "Bad/Name"
    ws.name = "Final"
    assert ws.title == "Final"


def test_remove_sheet_variants() -> None:
    wb = rp.Workbook()
    a = wb.active
    b = wb.create_sheet("B")
    c = wb.create_sheet("C")
    wb.remove(b)
    assert wb.sheetnames == ["Sheet", "C"]
    del wb["C"]
    assert wb.sheetnames == ["Sheet"]
    assert wb.active is a
    with pytest.raises(KeyError):
        wb.remove("Missing")
    wb.create_sheet("D")
    wb.remove(a)
    assert wb.active.title == "D"


def test_workbook_getitem_missing_and_invalid() -> None:
    wb = rp.Workbook()
    with pytest.raises(KeyError):
        _ = wb["Missing"]
    with pytest.raises(TypeError):
        _ = wb[1.5]  # type: ignore[index]
    assert wb[-1] is wb.active


def test_active_setter_accepts_index_and_worksheet() -> None:
    wb = rp.Workbook()
    second = wb.create_sheet("Second")
    wb.active = second
    assert wb.active is second
    wb.active = 0
    assert wb.active.title == "Sheet"
    with pytest.raises(IndexError):
        wb.active = 5
    with pytest.raises(ValueError):
        wb.active = rp.Workbook().active


def test_active_sheet_is_persisted() -> None:
    wb = rp.Workbook()
    wb.active = wb.create_sheet("Second")
    wb.active["A1"] = "active sheet"
    data = wb.to_bytes()
    # openpyxl exposes which sheet is active in the workbook view.
    opx = openpyxl.load_workbook(io.BytesIO(data))
    assert opx.active.title == "Second"
    assert opx["Second"]["A1"].value == "active sheet"


# ---------------------------------------------------------------------------
# Cell access and values
# ---------------------------------------------------------------------------


def test_cell_assignment_and_access() -> None:
    wb = rp.Workbook()
    ws = wb.active
    ws["A1"] = "hello"
    ws["B2"] = 42
    ws.cell(3, 3, "via cell")
    ws.cell(row=4, column=4).value = "value setter"
    assert ws["A1"].value == "hello"
    assert ws["B2"].value == 42
    assert ws["C3"].value == "via cell"
    assert ws["D4"].value == "value setter"
    assert ws.cell(1, 1) is ws["A1"]
    assert ws.cell("B2") is ws["B2"]
    cell = ws["A1"]
    assert (cell.row, cell.column, cell.column_letter, cell.coordinate) == (1, 1, "A", "A1")
    assert cell.parent is ws
    assert cell == ws.cell(1, 1)
    assert hash(cell) == hash(ws.cell(1, 1))
    assert "Cell 'Sheet'.A1" in repr(cell)
    assert cell.offset(1, 1) is ws["B2"]
    assert cell.offset(0, 0) is cell


def test_cell_coordinate_validation() -> None:
    wb = rp.Workbook()
    ws = wb.active
    with pytest.raises(ValueError):
        ws.cell(0, 1)
    with pytest.raises(ValueError):
        ws.cell(1, 0)
    with pytest.raises(ValueError):
        ws.cell("A0")
    with pytest.raises(ValueError):
        ws.cell("XFE1")
    with pytest.raises(ValueError):
        ws.cell(1_048_577, 1)
    with pytest.raises(ValueError):
        ws.cell(1, 16_385)
    with pytest.raises(TypeError):
        ws.cell("A1", 1)
    with pytest.raises(TypeError):
        ws.cell(1.5, 1)
    with pytest.raises(TypeError):
        ws.cell(True, 1)
    with pytest.raises(TypeError):
        ws.cell("A1")["x"] = 1  # type: ignore[index]


def test_range_getitem_returns_cell_matrix() -> None:
    wb = rp.Workbook()
    ws = wb.active
    ws["A1"] = 1
    ws["B1"] = 2
    ws["A2"] = 3
    ws["B2"] = 4
    matrix = ws["A1:B2"]
    assert isinstance(matrix, tuple) and len(matrix) == 2
    assert [[cell.value for cell in row] for row in matrix] == [[1, 2], [3, 4]]
    assert isinstance(ws["$A$1:$A$2"], tuple)


def test_range_assignment_rejected() -> None:
    wb = rp.Workbook()
    ws = wb.active
    with pytest.raises(ValueError):
        ws["A1:B2"] = 1


def test_cell_value_types_roundtrip() -> None:
    wb = rp.Workbook()
    ws = wb.active
    values = [
        ("A1", "text"),
        ("A2", 42),
        ("A3", -3.25),
        ("A4", True),
        ("A5", False),
        ("A6", dt.datetime(2024, 1, 2, 3, 4, 5)),
        ("A7", dt.date(2024, 2, 3)),
        ("A8", dt.time(10, 20, 30)),
        ("A9", dt.timedelta(hours=26, minutes=5)),
        ("A10", decimal.Decimal("12.50")),
        ("A11", "Tiếng Việt 日本語 😀"),
        ("A12", "<xml> & 'quotes'"),
    ]
    for coord, value in values:
        ws[coord] = value
    ws["A13"] = None
    rows = _rows(wb.to_bytes())
    assert rows[0][0] == "text"
    assert rows[1][0] == 42
    assert rows[2][0] == -3.25
    assert rows[3][0] is True
    assert rows[4][0] is False
    assert rows[5][0] == dt.datetime(2024, 1, 2, 3, 4, 5)
    assert rows[6][0] == dt.datetime(2024, 2, 3, 0, 0)
    assert rows[7][0] == dt.time(10, 20, 30)
    assert rows[8][0] == dt.timedelta(hours=26, minutes=5)
    assert rows[9][0] == 12.5
    assert rows[10][0] == "Tiếng Việt 日本語 😀"
    assert rows[11][0] == "<xml> & 'quotes'"
    # A trailing explicit None is not emitted as a stored cell, so the stored
    # used range ends at row 12; requesting row 13 pads with None.
    assert len(rows) == 12
    assert _rows(wb.to_bytes())[0:1] and ws["A13"].value is None
    with rp.load_workbook(wb.to_bytes(), read_only=True) as ro:
        padded = list(ro.worksheets[0].iter_rows(min_row=13, max_row=13, values_only=True))
        assert padded == [(None,)]


def test_date_cells_get_default_number_formats() -> None:
    wb = rp.Workbook()
    ws = wb.active
    ws["A1"] = dt.date(2024, 1, 2)
    ws["A2"] = dt.datetime(2024, 1, 2, 3, 4, 5)
    ws["A3"] = dt.time(3, 4, 5)
    ws["A4"] = dt.timedelta(hours=5, minutes=30)
    assert ws["A1"].number_format == "yyyy-mm-dd"
    assert ws["A2"].number_format == "yyyy-mm-dd hh:mm:ss"
    assert ws["A3"].number_format == "hh:mm:ss"
    assert ws["A4"].number_format == "[h]:mm:ss"
    ws["B1"] = dt.date(2024, 1, 2)
    ws["B1"].number_format = "dd/mm/yyyy"
    ws["B1"].value = dt.date(2024, 1, 3)
    assert ws["B1"].number_format == "dd/mm/yyyy"


def test_cell_data_types() -> None:
    wb = rp.Workbook()
    ws = wb.active
    ws["A1"] = "text"
    ws["A2"] = 12
    ws["A3"] = 1.5
    ws["A4"] = True
    ws["A5"] = dt.datetime(2024, 1, 1)
    ws["A6"] = "=SUM(B1:B2)"
    ws["A7"] = "#DIV/0!"
    ws["A8"] = decimal.Decimal("1.2")
    ws["A9"] = None
    assert ws["A1"].data_type == "s"
    assert ws["A2"].data_type == "n"
    assert ws["A3"].data_type == "n"
    assert ws["A4"].data_type == "b"
    assert ws["A5"].data_type == "d"
    assert ws["A6"].data_type == "f"
    assert ws["A7"].data_type == "e"
    assert ws["A8"].data_type == "n"
    assert ws["A9"].data_type == "n"
    assert ws["A5"].is_date is True
    assert ws["A2"].is_date is False


def test_date_fixture_serial_detection_for_numeric_dates() -> None:
    wb = rp.Workbook()
    ws = wb.active
    ws["A1"] = 45293
    ws["A2"] = 45293
    ws["A2"].number_format = "yyyy-mm-dd"
    assert ws["A1"].is_date is False
    assert ws["A2"].is_date is True


def test_deleting_and_clearing_cells() -> None:
    wb = rp.Workbook()
    ws = wb.active
    ws["A1"] = "x"
    ws["A1"].font.bold = True
    del ws["A1"]
    assert ws["A1"].value is None
    assert ws["A1"].has_style is False
    ws["B2"] = 5
    ws.clear_cell(2, 2)
    assert ws["B2"].value is None
    with pytest.raises(ValueError):
        ws.clear_cell(0, 1)
    with pytest.raises(ValueError):
        del ws["A1:B2"]


def test_literal_equals_string_and_formulas() -> None:
    wb = rp.Workbook()
    ws = wb.active
    ws["A1"] = "=1+1"
    ws["A2"] = "plain"
    ws.write_string(2, 0, "=literal+text")
    ws.write_formula(3, 0, "SUM(A1:A1)", value=2)
    ws.write_formula(4, 0, "=A1*3")
    ws["A6"] = "=SUM(A1:A2)"
    data = wb.to_bytes()
    rows = _rows(data)
    assert rows[0][0] == "=1+1"
    assert rows[2][0] == "=literal+text"
    assert rows[3][0] == "=SUM(A1:A1)"
    assert rows[4][0] == "=A1*3"
    assert rows[5][0] == "=SUM(A1:A2)"
    cached = _rows(data, data_only=True)
    assert cached[3][0] == 2
    wb.close()
    opx = openpyxl.load_workbook(io.BytesIO(data), data_only=False)
    assert opx.active["A1"].value == "=1+1"
    assert opx.active["A3"].value == "=literal+text"
    assert opx.active["A4"].value == "=SUM(A1:A1)"


def test_formula_cache_is_discarded_when_value_is_replaced() -> None:
    wb = rp.Workbook()
    ws = wb.active
    ws.write_formula(0, 0, "=1+1", value=2)
    ws["A1"] = 99
    ws["A1"] = "=3+3"
    data = wb.to_bytes()
    # The previous cached value (2) was discarded; xlsxwriter stores its
    # default formula result 0 when no new cache is supplied.
    assert _rows(data, data_only=True)[0][0] == 0
    assert _rows(data)[0][0] == "=3+3"


def test_empty_formula_rejected() -> None:
    wb = rp.Workbook()
    ws = wb.active
    with pytest.raises(ValueError):
        ws["A1"] = "="
    with pytest.raises(ValueError):
        ws.write_formula(0, 0, "   ")
    with pytest.raises(TypeError):
        ws.write_formula(0, 0, 123)  # type: ignore[arg-type]


def test_write_number_and_boolean_validate_types() -> None:
    wb = rp.Workbook()
    ws = wb.active
    with pytest.raises(TypeError):
        ws.write_number(0, 0, True)
    with pytest.raises(TypeError):
        ws.write_number(0, 0, "12")
    with pytest.raises(TypeError):
        ws.write_boolean(0, 0, 1)
    ws.write_number(0, 0, 12)
    ws.write_boolean(1, 0, True)
    assert ws["A1"].value == 12
    assert ws["A2"].value is True


def test_write_blank_with_format_is_preserved() -> None:
    wb = rp.Workbook()
    ws = wb.active
    fill = rp.Format({"bg_color": "#FFEEAA"})
    ws.write_blank(0, 0, None, fill)
    ws.write_blank(1, 0, None, None)
    data = wb.to_bytes()
    opx = openpyxl.load_workbook(io.BytesIO(data)).active
    assert opx["A1"].value is None
    assert opx["A1"].fill.fgColor.rgb == "FFFFEEAA"
    assert opx["A2"].value is None


# ---------------------------------------------------------------------------
# xlsxwriter-style writers and openpyxl-style append
# ---------------------------------------------------------------------------


def test_write_row_column_and_returns() -> None:
    wb = rp.Workbook()
    ws = wb.active
    assert ws.write_row(0, 0, ["a", "b", "c"]) == 3
    assert ws.write_column(1, 0, [1, 2, 3]) == 3
    assert ws.write(4, 1, "single").value == "single"
    assert ws.write_string(4, 2, "=literal").value == "=literal"
    data = wb.to_bytes()
    rows = _rows(data)
    assert rows[0] == ("a", "b", "c")
    assert rows[1][0] == 1 and rows[2][0] == 2 and rows[3][0] == 3
    assert rows[4][1] == "single"
    assert rows[4][2] == "=literal"


def test_xlsxwriter_style_writers_apply_formats() -> None:
    wb = rp.Workbook()
    ws = wb.active
    fmt = wb.add_format({"bold": True, "num_format": "0.00"})
    ws.write(0, 0, 1.5, fmt)
    ws.write_number(1, 0, 2.5, fmt)
    ws.write_boolean(2, 0, True, fmt)
    ws.write_datetime(3, 0, dt.date(2024, 1, 2), wb.add_format({"num_format": "yyyy-mm-dd"}))
    ws.write_url(4, 0, "https://example.com", None, "Example", "tooltip")
    ws.write_url(5, 0, "internal:Sheet1!A1")
    data = wb.to_bytes()
    rows = _rows(data)
    assert rows[0][0] == 1.5 and rows[1][0] == 2.5 and rows[2][0] is True
    assert rows[3][0] == dt.datetime(2024, 1, 2, 0, 0)
    assert rows[4][0] == "Example"
    assert rows[5][0] == "Sheet1!A1"
    with rp.load_workbook(data, read_only=True) as ro:
        links = ro.worksheets[0].hyperlinks
        assert links[0].target == "https://example.com"
        assert links[0].tooltip == "tooltip"
        assert links[1].target is None
        assert links[1].location == "Sheet1!A1"


def test_append_lists_and_mapping() -> None:
    wb = rp.Workbook()
    ws = wb.active
    ws.append(["name", "score"])
    ws.append(["Alice", 10])
    ws.append(("Bob", 20))
    ws.append({"name": "Chi", "score": 30})
    ws.append_rows([["Dũng", 40], ["Eve", 50]])
    assert ws.max_row == 6
    assert ws.max_column == 2
    with pytest.raises(KeyError):
        ws.append({"name": "X", "unknown": 1})
    data = wb.to_bytes()
    rows = _rows(data)
    assert rows == [
        ("name", "score"),
        ("Alice", 10),
        ("Bob", 20),
        ("Chi", 30),
        ("Dũng", 40),
        ("Eve", 50),
    ]


def test_append_mapping_requires_header_row() -> None:
    wb = rp.Workbook()
    ws = wb.active
    with pytest.raises(ValueError, match="without a header row"):
        ws.append({"a": 1})


def test_append_with_format() -> None:
    wb = rp.Workbook()
    ws = wb.active
    fmt = rp.Format({"font_color": "red"})
    ws.append(["header"], format=fmt)
    ws.append_rows([[1], [2]], format=fmt)
    data = wb.to_bytes()
    opx = openpyxl.load_workbook(io.BytesIO(data)).active
    assert opx["A1"].font.color.rgb == "FFFF0000"
    assert opx["A2"].font.color.rgb == "FFFF0000"
    assert opx["A3"].font.color.rgb == "FFFF0000"


# ---------------------------------------------------------------------------
# Merges
# ---------------------------------------------------------------------------


def test_merge_cells_and_collection() -> None:
    wb = rp.Workbook()
    ws = wb.active
    assert len(ws.merged_cells) == 0
    ws["A1"] = "Title"
    ws.merge_cells("A1:C1")
    assert "A1:C1" in ws.merged_cells
    assert len(ws.merged_cells) == 1
    ranges = ws.merged_cells.ranges
    assert [str(item) for item in ranges] == ["A1:C1"]
    assert isinstance(ranges[0], CellRange)
    assert ranges[0].min_row == 1 and ranges[0].max_col == 3
    assert ranges[0].min_column == 1 and ranges[0].max_column == 3
    assert tuple(ranges[0])[0] == (1, 1)
    assert ranges[0] == "A1:C1"
    assert ranges[0] == CellRange("$A$1:$C$1")
    assert hash(ranges[0]) == hash("A1:C1")
    data = wb.to_bytes()
    opx = openpyxl.load_workbook(io.BytesIO(data)).active
    assert "A1:C1" in {str(r) for r in opx.merged_cells.ranges}
    assert opx["A1"].value == "Title"
    assert _rows(data)[0][0] == "Title"


def test_merge_range_writes_value_and_format() -> None:
    wb = rp.Workbook()
    ws = wb.active
    fmt = wb.add_format({"bold": True, "align": "center", "bg_color": "#DDDDDD"})
    ws.merge_range(0, 0, 0, 2, "Merged", fmt)
    ws.merge_range(1, 0, 2, 1, 123)
    assert ws["A1"].value == "Merged"
    assert ws["A2"].value == 123
    data = wb.to_bytes()
    opx = openpyxl.load_workbook(io.BytesIO(data)).active
    assert {str(r) for r in opx.merged_cells.ranges} == {"A1:C1", "A2:B3"}
    assert opx["A1"].value == "Merged"
    assert opx["A1"].font.bold is True
    assert opx["A2"].value == 123


def test_merge_validation_overlap_and_single_cell() -> None:
    wb = rp.Workbook()
    ws = wb.active
    ws.merge_cells("A1:C1")
    with pytest.raises(ValueError, match="overlaps"):
        ws.merge_cells("B1:D1")
    with pytest.raises(ValueError, match="single cell"):
        ws.merge_cells("A5:A5")
    with pytest.raises(ValueError):
        ws.merge_cells("A1:C1", start_row=1)
    with pytest.raises(ValueError):
        ws.merge_cells()
    with pytest.raises(ValueError):
        ws.merge_range(3, 3, 3, 3, "x")
    with pytest.raises(ValueError):
        ws.merge_range(2, 2, 1, 1, "x")


def test_unmerge_cells_and_unknown_merge() -> None:
    wb = rp.Workbook()
    ws = wb.active
    ws.merge_cells(start_row=1, start_column=1, end_row=2, end_column=2)
    assert "A1:B2" in ws.merged_cells
    ws.merged_cells.discard("A1:B2")
    assert len(ws.merged_cells) == 0
    with pytest.raises(KeyError):
        ws.unmerge_cells("A1:B2")
    ws.merged_cells.discard("A1:B2")
    ws.merged_cells.add("C3:D4")
    ws.merged_cells.remove("C3:D4")
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=2)
    ws.unmerge_cells(start_row=1, start_column=1, end_row=1, end_column=2)
    assert len(ws.merged_cells) == 0


def test_merge_cells_existing_duplicate_is_idempotent() -> None:
    wb = rp.Workbook()
    ws = wb.active
    ws.merge_cells("A1:B1")
    ws.merge_cells("A1:B1")
    assert len(ws.merged_cells) == 1


# ---------------------------------------------------------------------------
# Dimensions, iteration and append metadata
# ---------------------------------------------------------------------------


def test_dimensions_and_iteration_on_new_sheet() -> None:
    wb = rp.Workbook()
    ws = wb.active
    assert ws.max_row == 0 and ws.max_column == 0
    assert ws.dimensions == "A1:A1"
    assert list(ws.iter_rows()) == []
    ws["C3"] = "x"
    assert ws.max_row == 3 and ws.max_column == 3
    assert ws.dimensions == "A1:C3"
    assert ws.min_row == 1 and ws.min_column == 1
    rows = list(ws.iter_rows(values_only=True))
    assert len(rows) == 3 and all(len(row) == 3 for row in rows)
    assert rows[2][2] == "x"
    assert rows[0] == (None, None, None)
    assert list(ws.iter_rows(min_row=3, max_row=3, min_col=3, max_col=3, values_only=True)) == [("x",)]
    assert list(ws.iter_cols(min_row=3, max_row=3, min_col=3, max_col=3, values_only=True)) == [("x",)]
    assert list(ws.values) == rows
    cells = list(ws)
    assert cells[2][2].value == "x"
    assert ws.calculate_dimension() == "A1:C3"


def test_dimensions_track_append_and_merge_range() -> None:
    wb = rp.Workbook()
    ws = wb.active
    ws.append([1, 2, 3])
    assert (ws.max_row, ws.max_column) == (1, 3)
    ws.append([4])
    assert (ws.max_row, ws.max_column) == (2, 3)
    ws.merge_range(4, 2, 5, 4, "merged")
    assert (ws.max_row, ws.max_column) == (6, 5)


def test_contains_and_iter_rows_invalid_bounds() -> None:
    wb = rp.Workbook()
    ws = wb.active
    ws["B2"] = "x"
    assert "B2" in ws
    assert "C3" not in ws
    assert "not-a-cell" not in ws
    assert 123 not in ws
    assert list(ws.iter_rows(min_row=5, max_row=1)) == []
    with pytest.raises(ValueError):
        list(ws.iter_rows(min_row=0))


# ---------------------------------------------------------------------------
# Sheet properties, panes and filters
# ---------------------------------------------------------------------------


def test_sheet_state_and_visibility_helpers() -> None:
    wb = rp.Workbook()
    ws = wb.active
    assert ws.sheet_state == "visible"
    ws.sheet_state = "hidden"
    assert ws.sheet_state == "hidden"
    ws.sheet_state = "veryHidden"
    assert ws.sheet_state == "veryHidden"
    ws.sheet_state = "visible"
    ws.hide()
    assert ws.sheet_state == "hidden"
    ws.very_hidden()
    assert ws.sheet_state == "veryHidden"
    ws.sheet_state = "visible"
    with pytest.raises(ValueError):
        ws.sheet_state = "invisible"
    other = wb.create_sheet("Other")
    other.activate()
    assert wb.active is other


def test_hidden_sheet_roundtrip() -> None:
    wb = rp.Workbook()
    wb.active["A1"] = "visible"
    hidden = wb.create_sheet("Hidden")
    hidden["A1"] = "secret"
    hidden.sheet_state = "hidden"
    very = wb.create_sheet("Very")
    very["A1"] = "secret2"
    very.sheet_state = "veryHidden"
    data = wb.to_bytes()
    with rp.load_workbook(data, read_only=True) as ro:
        assert [(s.title, s.sheet_state) for s in ro] == [
            ("Sheet", "visible"),
            ("Hidden", "hidden"),
            ("Very", "veryHidden"),
        ]


def test_tab_color_and_sheet_properties_proxy() -> None:
    wb = rp.Workbook()
    ws = wb.active
    assert ws.tab_color is None
    ws.set_tab_color("red")
    assert ws.tab_color == "FFFF0000"
    assert ws.sheet_properties.tabColor == rp.Color("FFFF0000")
    ws.sheet_properties.tabColor = "#00FF00"
    assert ws.tab_color == "FF00FF00"
    ws.sheet_properties.tabColor = None
    assert ws.tab_color is None
    ws.tab_color = "blue"
    wb.save(io.BytesIO())  # ensure no error with tab color
    wb.create_sheet("Colored").tab_color = "yellow"


def test_freeze_panes_assignments_and_calls() -> None:
    wb = rp.Workbook()
    ws = wb.active
    assert str(ws.freeze_panes) == ""
    assert not ws.freeze_panes
    ws.freeze_panes = "B2"
    assert str(ws.freeze_panes) == "B2"
    assert ws.freeze_panes == "B2"
    assert ws.freeze_panes != "A2"
    assert bool(ws.freeze_panes) is True
    ws.freeze_panes = "A1"
    assert ws.freeze_panes == ""
    ws.freeze_panes(1, 0)
    assert ws.freeze_panes == "A2"
    ws.freeze_panes(2, 2)
    assert ws.freeze_panes == "C3"
    ws.freeze_panes = None
    assert ws.freeze_panes == None  # noqa: E711
    assert str(ws.freeze_panes) == ""
    ws.freeze_panes = (1, 1)
    assert ws.freeze_panes == "B2"
    ws.freeze_panes(1, 1, top_row=2, left_col=3)
    assert ws.freeze_panes == "D3"
    with pytest.raises(TypeError):
        ws.freeze_panes = 123
    with pytest.raises(ValueError):
        ws.freeze_panes(-1, 0)
    ws.freeze_panes(0, 0)
    assert ws.freeze_panes == None  # noqa: E711


def test_freeze_panes_roundtrip() -> None:
    wb = rp.Workbook()
    ws = wb.active
    ws["A1"] = "x"
    ws.freeze_panes = "B2"
    data = wb.to_bytes()
    assert openpyxl.load_workbook(io.BytesIO(data)).active.freeze_panes == "B2"


def test_autofilter_method_and_ref() -> None:
    wb = rp.Workbook()
    ws = wb.active
    assert ws.auto_filter.ref is None
    ws.autofilter(0, 0, 4, 2)
    assert ws.auto_filter.ref == "A1:C5"
    ws.auto_filter.ref = "B2:D10"
    assert ws.auto_filter.ref == "B2:D10"
    ws.auto_filter.ref = None
    assert ws.auto_filter.ref is None
    with pytest.raises(TypeError):
        ws.auto_filter.ref = 123
    ws.auto_filter.ref = "A1:C5"
    ws["A1"] = "h1"
    ws["B1"] = "h2"
    ws["C1"] = "h3"
    data = wb.to_bytes()
    assert openpyxl.load_workbook(io.BytesIO(data)).active.auto_filter.ref == "A1:C5"


def test_gridlines_zoom_and_rtl() -> None:
    wb = rp.Workbook()
    ws = wb.active
    assert ws.sheet_view.showGridLines is True
    ws.sheet_view.showGridLines = False
    assert ws.sheet_view.showGridLines is False
    ws.hide_gridlines(0)
    assert ws.sheet_view.showGridLines is True
    ws.hide_gridlines(2)
    assert ws.sheet_view.showGridLines is False
    with pytest.raises(ValueError):
        ws.hide_gridlines(3)
    ws.set_zoom(125)
    assert ws.sheet_view.zoomScale == 125
    ws.sheet_view.zoomScale = 90
    assert ws._zoom == 90
    with pytest.raises(ValueError):
        ws.set_zoom(5)
    ws.set_right_to_left(True)
    assert ws._right_to_left is True
    ws["A1"] = "x"
    data = wb.to_bytes()
    opx = openpyxl.load_workbook(io.BytesIO(data)).active
    assert opx.sheet_view.showGridLines is False
    assert opx.sheet_view.zoomScale == 90
    assert opx.sheet_view.rightToLeft is True


# ---------------------------------------------------------------------------
# Rows, columns and dimensions
# ---------------------------------------------------------------------------


def test_column_dimensions_mapping() -> None:
    wb = rp.Workbook()
    ws = wb.active
    ws.column_dimensions["A"].width = 24
    ws.column_dimensions["B"].hidden = True
    ws.column_dimensions[3].width = 30
    assert list(ws.column_dimensions) == ["A", "B", "C"]
    assert len(ws.column_dimensions) == 3
    assert "A" in ws.column_dimensions and "D" not in ws.column_dimensions
    assert ws.column_dimensions["A"].width == 24
    assert ws.column_dimensions.get("D") is None
    assert ws.column_dimensions.get(1) is ws.column_dimensions["A"]
    assert "ColumnDimension" in repr(ws.column_dimensions["A"])
    with pytest.raises(ValueError):
        ws.column_dimensions["A"].width = -1
    with pytest.raises(ValueError):
        ws.column_dimensions["A"].width = 300
    with pytest.raises(ValueError):
        _ = ws.column_dimensions[0]
    with pytest.raises(TypeError):
        _ = ws.column_dimensions[1.5]
    with pytest.raises(ValueError):
        _ = ws.column_dimensions["XFE"]


def test_column_dimensions_are_saved() -> None:
    wb = rp.Workbook()
    ws = wb.active
    ws["A1"] = "x"
    ws.column_dimensions["A"].width = 24
    ws.column_dimensions["C"].width = 11
    ws.column_dimensions["C"].hidden = True
    data = wb.to_bytes()
    opx = openpyxl.load_workbook(io.BytesIO(data)).active
    assert opx.column_dimensions["A"].width == pytest.approx(24.71, abs=0.05)
    assert opx.column_dimensions["C"].hidden is True


def test_row_dimensions_mapping_and_save() -> None:
    wb = rp.Workbook()
    ws = wb.active
    ws["A1"] = "x"
    ws.row_dimensions[1].height = 28
    ws.row_dimensions[2].hidden = True
    assert list(ws.row_dimensions) == [1, 2]
    assert len(ws.row_dimensions) == 2
    assert 1 in ws.row_dimensions and 3 not in ws.row_dimensions
    assert ws.row_dimensions.get(3) is None
    assert isinstance(ws.row_dimensions.get(1), object)
    assert "RowDimension" in repr(ws.row_dimensions[1])
    with pytest.raises(ValueError):
        ws.row_dimensions[1].height = -2
    with pytest.raises(ValueError):
        ws.row_dimensions[1].height = 500
    with pytest.raises(ValueError):
        _ = ws.row_dimensions[0]
    with pytest.raises(TypeError):
        _ = ws.row_dimensions["1"]
    data = wb.to_bytes()
    opx = openpyxl.load_workbook(io.BytesIO(data)).active
    assert opx.row_dimensions[1].height == pytest.approx(28, abs=0.3)
    assert opx.row_dimensions[2].hidden is True


def test_set_column_and_set_row_apply_format() -> None:
    wb = rp.Workbook()
    ws = wb.active
    fmt = wb.add_format({"num_format": "0.00%"})
    bold = wb.add_format({"bold": True})
    ws.set_column(0, 1, 18, fmt)
    ws.set_column(2, 2, None, None, {"hidden": True})
    ws.set_row(0, 25, bold)
    ws.set_row(2, None, None, {"hidden": True})
    ws["A1"] = 0.25
    ws["A2"] = 0.5
    ws["B2"] = 0.4
    data = wb.to_bytes()
    opx = openpyxl.load_workbook(io.BytesIO(data)).active
    assert opx["A2"].number_format == "0.00%"
    assert opx["B2"].number_format == "0.00%"
    assert opx["A1"].font.bold is True
    assert opx.row_dimensions[1].height == pytest.approx(25, abs=0.3)
    assert opx.row_dimensions[3].hidden is True
    assert opx.column_dimensions["C"].hidden is True


def test_set_column_and_row_validation() -> None:
    wb = rp.Workbook()
    ws = wb.active
    with pytest.raises(ValueError):
        ws.set_column(-1, 2)
    with pytest.raises(ValueError):
        ws.set_column(2, 1)
    with pytest.raises(ValueError):
        ws.set_column(0, 16384)
    with pytest.raises(ValueError):
        ws.set_row(-1)
    with pytest.raises(ValueError):
        ws.set_row(1_048_576)
    with pytest.raises(ValueError):
        ws.row_dimensions[1].height = 500


def test_default_row_height_is_saved() -> None:
    wb = rp.Workbook()
    ws = wb.active
    ws["A1"] = "x"
    ws.set_default_row(22)
    with pytest.raises(ValueError):
        ws.set_default_row(-1)
    data = wb.to_bytes()
    opx = openpyxl.load_workbook(io.BytesIO(data)).active
    # rust_xlsxwriter stores default row heights with pixel rounding (22pt -> 21.75pt).
    assert opx.sheet_format.defaultRowHeight == pytest.approx(21.75, abs=0.05)


def test_noop_page_setup_methods() -> None:
    wb = rp.Workbook()
    ws = wb.active
    assert ws.set_landscape() is None
    assert ws.set_portrait() is None
    assert ws.set_paper(9) is None
    assert ws.set_margins(left=1) is None
    assert ws.set_header("&CHeader") is None
    assert ws.set_footer("&CFooter") is None


# ---------------------------------------------------------------------------
# Images, properties, defined names, saving
# ---------------------------------------------------------------------------


def test_insert_image_and_invalid_inputs(tmp_path: Path, logo_png: Path) -> None:
    wb = rp.Workbook()
    ws = wb.active
    ws.insert_image(1, 1, logo_png, {"x_scale": 2.0, "y_scale": 1.5, "x_offset": 2, "y_offset": 3})
    assert ws.max_row == 2 and ws.max_column == 2
    with pytest.raises(FileNotFoundError):
        ws.insert_image(0, 0, tmp_path / "missing.png")
    with pytest.raises(ValueError):
        ws.insert_image(0, 0, logo_png, {"x_scale": 0})
    with pytest.raises(ValueError):
        ws.insert_image(0, 0, logo_png, {"y_offset": -1})
    with pytest.raises(ValueError):
        ws.insert_image(-1, 0, logo_png)
    data = wb.to_bytes()
    with zipfile_files(data) as names:
        assert any(name.startswith("xl/media/") for name in names)


class zipfile_files:
    def __init__(self, data: bytes) -> None:
        self.data = data

    def __enter__(self):
        import zipfile

        self.archive = zipfile.ZipFile(io.BytesIO(self.data))
        return self.archive.namelist()

    def __exit__(self, *exc) -> None:
        self.archive.close()


def test_document_properties_and_defined_names_roundtrip() -> None:
    wb = rp.Workbook()
    wb.active["A1"] = 1
    wb.properties.title = "My Title"
    wb.properties.subject = "My Subject"
    wb.properties.creator = "Author"
    wb.properties.description = "Description"
    wb.properties.keywords = "a,b"
    wb.properties.category = "Cat"
    wb.properties.status = "Draft"
    wb.properties.company = "ACME"
    wb.properties.manager = "Boss"
    wb.define_name("MyRange", "Sheet!$A$1")
    wb.defined_names["Other"] = "=Sheet!$A$1:$A$1"
    assert wb.defined_names["MyRange"] == "Sheet!$A$1"
    with pytest.raises(ValueError):
        wb.define_name("", "Sheet!$A$1")
    with pytest.raises(ValueError):
        wb.define_name("X", "")
    data = wb.to_bytes()
    with rp.load_workbook(data, read_only=True) as ro:
        assert ro.properties.title == "My Title"
        assert ro.properties.subject == "My Subject"
        assert ro.properties.creator == "Author"
        assert ro.properties.description == "Description"
        assert ro.properties.keywords == "a,b"
        assert ro.properties.category == "Cat"
        assert ro.defined_names["MyRange"] == "Sheet!$A$1"
        assert ro.defined_names["Other"] == "Sheet!$A$1:$A$1"
    opx = openpyxl.load_workbook(io.BytesIO(data))
    assert opx.properties.title == "My Title"
    assert opx.properties.creator == "Author"
    assert "MyRange" in opx.defined_names


def test_document_properties_repr_and_custom() -> None:
    props = rp.DocumentProperties(title="T", creator="C", custom_properties={"k": "v"})
    assert props.title == "T" and props.creator == "C"
    assert props.custom_properties == {"k": "v"}
    assert "DocumentProperties" in repr(props)
    native = props.to_native_dict()
    assert native["title"] == "T"
    assert native["author"] == "C"


@pytest.mark.parametrize("target_kind", ["path", "pathlib", "bytesio"])
def test_save_targets(tmp_path: Path, target_kind: str) -> None:
    wb = rp.Workbook()
    wb.active["A1"] = 123
    if target_kind == "path":
        target = str(tmp_path / "out.xlsx")
        wb.save(target)
        data = Path(target).read_bytes()
    elif target_kind == "pathlib":
        target = tmp_path / "out.xlsx"
        wb.save(target)
        data = target.read_bytes()
    else:
        buffer = io.BytesIO()
        wb.save(buffer)
        data = buffer.getvalue()
    assert _rows(data)[0][0] == 123


def test_workbook_can_be_saved_multiple_times() -> None:
    wb = rp.Workbook()
    ws = wb.active
    ws["A1"] = 1
    first = wb.to_bytes()
    ws["A1"] = 2
    ws["B1"] = "new"
    second = wb.to_bytes()
    assert _rows(first)[0] == (1,)
    assert _rows(second)[0] == (2, "new")
    wb.close()
    with pytest.raises(RuntimeError):
        wb.to_bytes()


def test_closed_workbook_rejects_operations() -> None:
    wb = rp.Workbook()
    ws = wb.active
    wb.close()
    wb.close()  # idempotent
    with pytest.raises(RuntimeError):
        wb.create_sheet("X")
    with pytest.raises(RuntimeError):
        wb.save("never.xlsx")


def test_context_manager_closes_without_saving() -> None:
    wb = rp.Workbook()
    with wb as entered:
        assert entered is wb
        entered.active["A1"] = "x"
    with pytest.raises(RuntimeError):
        wb.save("x.xlsx")


def test_save_empty_workbook_raises() -> None:
    wb = rp.Workbook()
    wb.remove(wb.active)
    with pytest.raises(ValueError, match="at least one worksheet"):
        wb.to_bytes()


def test_save_all_hidden_sheets_raises() -> None:
    wb = rp.Workbook()
    ws = wb.active
    ws.sheet_state = "hidden"
    with pytest.raises(ValueError, match="visible"):
        wb.to_bytes()


def test_workbook_repr() -> None:
    assert "Workbook(" in repr(rp.Workbook())
    assert "mode='editable'" in repr(rp.Workbook())


def test_sheet_repr() -> None:
    wb = rp.Workbook()
    assert repr(wb.active) == "<Worksheet 'Sheet'>"
