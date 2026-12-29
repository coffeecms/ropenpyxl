"""Read-only / loaded reader tests backed by calamine."""

from __future__ import annotations

import datetime as dt
import io
from pathlib import Path

import pytest

import ropenpyxl as rp
from ropenpyxl import _core

from conftest import ASSETS


# ---------------------------------------------------------------------------
# Workbook-level access
# ---------------------------------------------------------------------------


def test_read_only_workbook_basic_metadata() -> None:
    wb = rp.load_workbook(ASSETS / "basic.xlsx", read_only=True)
    assert wb.sheetnames == ["Sheet1", "Empty", "Hidden"]
    assert len(wb) == 3
    assert wb.read_only is True
    assert wb.data_only is False
    assert wb.active is wb["Sheet1"]
    assert [sheet.title for sheet in wb] == wb.sheetnames
    assert wb["Hidden"].sheet_state == "hidden"
    assert wb["Sheet1"].sheet_state == "visible"
    wb.close()


def test_read_only_workbook_lookup_variants() -> None:
    with rp.load_workbook(ASSETS / "basic.xlsx", read_only=True) as wb:
        assert wb[0] is wb["Sheet1"]
        assert wb["sheet1"] is wb["Sheet1"]  # case-insensitive convenience
        assert wb["SHEET1"] is wb["Sheet1"]
        assert "Hidden" in wb
        assert "hidden" in wb
        assert "Missing" not in wb
        assert wb.index(wb["Empty"]) == 1
        with pytest.raises(KeyError):
            _ = wb["Missing"]
        with pytest.raises(TypeError):
            _ = wb[1.5]  # type: ignore[index]
        with pytest.raises(IndexError):
            _ = wb[99]


def test_read_only_workbook_properties_and_defined_names() -> None:
    with rp.load_workbook(ASSETS / "basic.xlsx", read_only=True) as wb:
        assert wb.properties.title == "Basic Fixture"
        assert wb.properties.creator == "ropenpyxl tests"
        assert wb.properties.subject == "Basic values and formulas"
        assert wb.defined_names["Scores"] == "Sheet1!$D$2:$D$6"
        assert wb.has_vba is False
        assert isinstance(wb.raw_properties, dict)


def test_read_only_workbook_repr_and_close() -> None:
    wb = _core.NativeReader(path=str(ASSETS / "basic.xlsx"))
    assert "NativeReader" in repr(wb)
    assert len(wb) == 3
    assert wb.is_closed() is False
    wb.close()
    assert wb.is_closed() is True
    wb.close()  # idempotent
    with pytest.raises(RuntimeError):
        wb.get_cell("Sheet1", 1, 1)
    with pytest.raises(RuntimeError):
        wb.sheet_bounds("Sheet1")


def test_read_only_workbook_context_manager_closes() -> None:
    with rp.load_workbook(ASSETS / "basic.xlsx", read_only=True) as wb:
        sheet = wb["Sheet1"]
        assert sheet["A1"].value == "id"
    with pytest.raises(RuntimeError):
        _ = sheet["A2"].value


def test_read_only_workbook_operations_after_close() -> None:
    wb = rp.load_workbook(ASSETS / "basic.xlsx", read_only=True)
    wb.close()
    wb.close()
    with pytest.raises(RuntimeError):
        wb["Sheet1"].cell(1, 1).value
    with pytest.raises(RuntimeError):
        list(wb["Sheet1"].iter_rows(values_only=True))


# ---------------------------------------------------------------------------
# Worksheet dimensions and iteration
# ---------------------------------------------------------------------------


def test_worksheet_dimensions_basic() -> None:
    with rp.load_workbook(ASSETS / "basic.xlsx", read_only=True) as wb:
        sheet = wb["Sheet1"]
        assert sheet.max_row == 9
        assert sheet.max_column == 6
        assert sheet.min_row == 1
        assert sheet.min_column == 1
        assert sheet.dimensions == "A1:F9"
        assert sheet.calculate_dimension() == "A1:F9"


def test_empty_worksheet_dimensions_and_iteration() -> None:
    with rp.load_workbook(ASSETS / "basic.xlsx", read_only=True) as wb:
        sheet = wb["Empty"]
        assert sheet.max_row == 0
        assert sheet.max_column == 0
        assert sheet.dimensions == "A1:A1"
        assert list(sheet.iter_rows(values_only=True)) == []
        assert list(sheet.iter_cols(values_only=True)) == []
        assert list(sheet.values) == []


def test_iter_rows_values_only_yields_tuples() -> None:
    with rp.load_workbook(ASSETS / "basic.xlsx", read_only=True) as wb:
        rows = list(wb["Sheet1"].iter_rows(values_only=True))
        assert len(rows) == 9
        assert all(isinstance(row, tuple) for row in rows)
        assert rows[0] == ("id", "name", "active", "score", "joined", "note")
        assert rows[1][:4] == (1, "Alice", True, 98.5)
        assert isinstance(rows[1][4], dt.datetime)
        assert rows[5] == (5, None, False, None, None, "last")
        assert rows[7] == ("Total", None, None, "=SUM(D2:D6)", None, None)
        assert rows[8][0] == "=1+1"


def test_iter_rows_bounds() -> None:
    with rp.load_workbook(ASSETS / "basic.xlsx", read_only=True) as wb:
        sheet = wb["Sheet1"]
        rows = list(sheet.iter_rows(min_row=2, max_row=3, min_col=2, max_col=4, values_only=True))
        assert rows == [("Alice", True, 98.5), ("Bob", False, 87.25)]
        assert list(sheet.iter_rows(min_row=5, max_row=2, values_only=True)) == []
        assert list(sheet.iter_rows(min_row=2, max_row=2, min_col=3, max_col=2, values_only=True)) == []


def test_iter_rows_pads_explicit_range_with_none() -> None:
    with rp.load_workbook(ASSETS / "basic.xlsx", read_only=True) as wb:
        sheet = wb["Sheet1"]
        rows = list(sheet.iter_rows(min_row=8, max_row=9, min_col=5, max_col=7, values_only=True))
        assert rows == [(None, None, None), (None, None, None)]


def test_iter_rows_returns_cells_when_values_only_false() -> None:
    with rp.load_workbook(ASSETS / "basic.xlsx", read_only=True) as wb:
        rows = list(wb["Sheet1"].iter_rows(min_row=1, max_row=2, min_col=1, max_col=2))
        assert isinstance(rows[0][0], rp.ReadOnlyCell)
        assert rows[0][0].value == "id"
        assert rows[1][1].value == "Alice"


def test_iter_cols_values_and_cells() -> None:
    with rp.load_workbook(ASSETS / "basic.xlsx", read_only=True) as wb:
        sheet = wb["Sheet1"]
        cols = list(sheet.iter_cols(min_row=1, max_row=3, min_col=1, max_col=2, values_only=True))
        assert cols[0] == ("id", 1, 2)
        assert cols[1] == ("name", "Alice", "Bob")
        cell_cols = list(sheet.iter_cols(min_row=1, max_row=2, min_col=1, max_col=1))
        assert isinstance(cell_cols[0][0], rp.ReadOnlyCell)
        assert cell_cols[0][1].value == 1
        assert list(sheet.iter_cols(min_row=5, max_row=1, values_only=True)) == []


def test_values_property_and_worksheet_iteration() -> None:
    with rp.load_workbook(ASSETS / "basic.xlsx", read_only=True) as wb:
        sheet = wb["Sheet1"]
        assert list(sheet.values) == list(sheet.iter_rows(values_only=True))
        materialised = list(sheet)
        assert len(materialised) == 9
        assert materialised[0][0].value == "id"


def test_iter_rows_invalid_bounds() -> None:
    with rp.load_workbook(ASSETS / "basic.xlsx", read_only=True) as wb:
        with pytest.raises(ValueError):
            list(wb["Sheet1"].iter_rows(min_row=0, values_only=True))
        with pytest.raises(ValueError):
            list(wb["Sheet1"].iter_cols(min_col=0, values_only=True))


def test_native_iter_rows_rejects_zero_bounds() -> None:
    reader = _core.NativeReader(path=str(ASSETS / "basic.xlsx"))
    try:
        with pytest.raises(ValueError):
            reader.iter_rows("Sheet1", 0, 1, 1, 1)
        with pytest.raises(ValueError):
            reader.iter_rows("Sheet1", 1, 1, 0, 1)
        with pytest.raises(KeyError):
            reader.iter_rows("Nope", 1, 1, 1, 1)
    finally:
        reader.close()


# ---------------------------------------------------------------------------
# Cells, formulas, styles
# ---------------------------------------------------------------------------


def test_read_only_cell_values_and_types() -> None:
    with rp.load_workbook(ASSETS / "basic.xlsx", read_only=True) as wb:
        sheet = wb["Sheet1"]
        assert sheet["A2"].value == 1
        assert sheet["B2"].value == "Alice"
        assert sheet["C2"].value is True
        assert sheet["D2"].value == 98.5
        assert isinstance(sheet["E2"].value, dt.datetime)
        assert sheet["F2"].value == "top"
        assert sheet["A6"].value == 5
        assert sheet["B6"].value is None
        assert sheet["C6"].value is False
        assert sheet["D6"].value is None
        assert sheet["E6"].value is None
        assert sheet["F6"].value == "last"


def test_read_only_cell_coordinates_and_repr() -> None:
    with rp.load_workbook(ASSETS / "basic.xlsx", read_only=True) as wb:
        cell = wb["Sheet1"].cell(2, 2)
        assert (cell.row, cell.column, cell.column_letter, cell.coordinate) == (2, 2, "B", "B2")
        assert cell.parent is wb["Sheet1"]
        assert cell.data_type == "s"
        assert cell == wb["Sheet1"]["B2"]
        assert "ReadOnlyCell" in repr(cell)
        assert wb["Sheet1"]["C2"].data_type == "b"
        assert wb["Sheet1"]["D2"].data_type == "n"
        assert wb["Sheet1"]["E2"].data_type == "d"
        assert wb["Sheet1"]["D8"].data_type == "f"


def test_read_only_cell_is_immutable() -> None:
    with rp.load_workbook(ASSETS / "basic.xlsx", read_only=True) as wb:
        cell = wb["Sheet1"]["A1"]
        with pytest.raises(AttributeError):
            cell.value = "changed"
        assert cell.value == "id"


def test_read_only_cell_outside_dimensions_is_none() -> None:
    with rp.load_workbook(ASSETS / "basic.xlsx", read_only=True) as wb:
        sheet = wb["Sheet1"]
        assert sheet["Z99"].value is None
        assert sheet["A2"].value == 1


def test_getitem_range_returns_matrix_of_cells() -> None:
    with rp.load_workbook(ASSETS / "basic.xlsx", read_only=True) as wb:
        matrix = wb["Sheet1"]["A1:B2"]
        assert len(matrix) == 2
        assert all(len(row) == 2 for row in matrix)
        assert matrix[0][0].value == "id"
        assert matrix[1][1].value == "Alice"


def test_read_only_cell_lookup_rejects_bad_coordinates() -> None:
    with rp.load_workbook(ASSETS / "basic.xlsx", read_only=True) as wb:
        sheet = wb["Sheet1"]
        with pytest.raises(ValueError):
            sheet.cell(0, 1)
        with pytest.raises(ValueError):
            sheet.cell(1, 0)
        with pytest.raises(ValueError):
            sheet.cell(1_048_577, 1)
        with pytest.raises(ValueError):
            sheet.cell(1, 16_385)
        with pytest.raises(TypeError):
            sheet.cell("A1", 2)
        with pytest.raises(TypeError):
            sheet.cell(1)
        with pytest.raises(TypeError):
            sheet.cell(1, 1, "cannot write")
        with pytest.raises(TypeError):
            _ = sheet[123]  # type: ignore[index]


def test_formula_mode_vs_data_only_mode() -> None:
    with rp.load_workbook(ASSETS / "formulas_cached.xlsx", read_only=True) as wb:
        sheet = wb["Calc"]
        assert sheet["C2"].value == "=SUM(A2:B2)"
        assert sheet["C3"].value == "=C2*2"
        assert sheet["C4"].value == '=IF(A2>5,"big","small")'
        assert sheet["C5"].value == "=C2+C3"
    with rp.load_workbook(ASSETS / "formulas_cached.xlsx", read_only=True, data_only=True) as wb:
        sheet = wb["Calc"]
        assert sheet["C2"].value == 30
        assert sheet["C3"].value == 60
        assert sheet["C4"].value == "big"
        assert sheet["C5"].value == 90


def test_formula_values_without_cached_results_are_none_in_data_only_mode() -> None:
    with rp.load_workbook(ASSETS / "basic.xlsx", read_only=True, data_only=True) as wb:
        sheet = wb["Sheet1"]
        assert sheet["D8"].value is None
        assert sheet["A9"].value is None
    with rp.load_workbook(ASSETS / "basic.xlsx", read_only=True, data_only=False) as wb:
        assert wb["Sheet1"]["D8"].value == "=SUM(D2:D6)"
        assert wb["Sheet1"]["A9"].value == "=1+1"


def test_get_formula_native_helper() -> None:
    reader = _core.NativeReader(path=str(ASSETS / "formulas_cached.xlsx"))
    try:
        assert reader.get_formula("Calc", 2, 3) == "SUM(A2:B2)"
        assert reader.get_formula("Calc", 2, 1) is None
        with pytest.raises(ValueError):
            reader.get_formula("Calc", 0, 1)
    finally:
        reader.close()


def test_styles_are_loaded_lazily_and_correctly() -> None:
    with rp.load_workbook(ASSETS / "styled.xlsx", read_only=True) as wb:
        sheet = wb["Styled"]
        header = sheet["A1"]
        assert header.font.name == "Arial"
        assert header.font.size == 14.0
        assert header.font.bold is True
        assert header.font.italic is True
        assert header.font.underline == "single"
        assert header.font.strike is True
        assert header.font.color.rgb == "FF112233"
        assert header.fill.patternType == "solid"
        assert header.fill.fgColor.rgb == "FFFFFF00"
        assert header.border.left.style == "thin"
        assert header.border.left.color.rgb == "FFFF0000"
        assert header.border.right.style == "medium"
        assert header.border.top.style == "dashed"
        assert header.border.top.color.rgb == "FF00FF00"
        assert header.border.bottom.style == "double"
        assert header.alignment.horizontal == "center"
        assert header.alignment.vertical == "center"
        assert header.alignment.wrap_text is True
        assert header.number_format == "@"
        assert header.protection.locked is False
        assert header.protection.hidden is True
        assert header.has_style is True


def test_default_style_cells_have_has_style_false() -> None:
    with rp.load_workbook(ASSETS / "basic.xlsx", read_only=True) as wb:
        cell = wb["Sheet1"]["A1"]
        assert cell.has_style is False
        assert cell.number_format == "General"
        assert cell.font.bold is False
        assert cell.fill.patternType is None


def test_style_for_unstyled_cell_in_styled_sheet() -> None:
    with rp.load_workbook(ASSETS / "styled.xlsx", read_only=True) as wb:
        assert wb["Styled"]["A3"].has_style is False
        assert wb["Styled"]["B2"].number_format == "#,##0.00"
        assert wb["Styled"]["B2"].font.bold is True
        assert wb["Styled"]["B2"].fill.fgColor.rgb == "FFDDEEFF"
        assert wb["Styled"]["B2"].alignment.horizontal == "right"
        assert wb["Styled"]["C2"].font.italic is True
        assert wb["Styled"]["C2"].font.underline == "double"
        assert wb["Styled"]["C6"].number_format == "0.00%"


def test_native_get_style_returns_dict_or_none() -> None:
    reader = _core.NativeReader(path=str(ASSETS / "styled.xlsx"))
    try:
        style = reader.get_style("Styled", 2, 2)
        assert isinstance(style, dict)
        assert style["font"]["bold"] is True
        assert style["fill"]["fg_color"] == "FFDDEEFF"
        assert style["fill"]["bg_color"] is None
        assert reader.get_style("Styled", 3, 1) is None
        with pytest.raises(ValueError):
            reader.get_style("Styled", 0, 1)
    finally:
        reader.close()


def test_merged_cells_on_read_only_worksheet() -> None:
    with rp.load_workbook(ASSETS / "styled.xlsx", read_only=True) as wb:
        sheet = wb["Styled"]
        assert len(sheet.merged_cells) == 1
        assert "A4:C4" in sheet.merged_cells
        assert "$A$4:$C$4" in sheet.merged_cells  # absolute references normalise
        assert "B4:C4" not in sheet.merged_cells
        ranges = sheet.merged_cells.ranges
        assert [str(item) for item in ranges] == ["A4:C4"]
        assert ranges[0].min_row == 4 and ranges[0].max_column == 3
        assert "A1:B1" not in sheet.merged_cells
        assert 123 not in sheet.merged_cells
        with pytest.raises(TypeError):
            sheet.merged_cells.add("A1:B1")
        with pytest.raises(TypeError):
            sheet.merged_cells.remove("A4:C4")


def test_hyperlinks_on_read_only_worksheet() -> None:
    with rp.load_workbook(ASSETS / "styled.xlsx", read_only=True) as wb:
        links = wb["Styled"].hyperlinks
        assert len(links) == 1
        link = links[0]
        assert link.ref == "A5"
        assert link.target == "https://example.com"
        assert link.location is None
        assert link.display == "Example"
        assert "Hyperlink" in repr(link)
        assert wb["Styled"]["A5"].value == "Example"


def test_types_fixture_values() -> None:
    with rp.load_workbook(ASSETS / "types.xlsx", read_only=True) as wb:
        sheet = wb["Types"]
        expected = {
            2: 42.0,
            3: -17.0,
            4: 0.0,
            5: 3.14159,
            6: 1234567890123.0,
            7: True,
            8: False,
            9: None,
            10: None,
            11: "Tiếng Việt 日本語 😀",
            12: "<tag> & \"quoted\" 'single'",
            13: dt.datetime(2024, 12, 31, 0, 0),
            14: dt.datetime(2024, 6, 15, 14, 30, 45),
            15: dt.time(23, 59, 58),
            16: dt.timedelta(days=1, seconds=43200),
            17: "https://example.com/path?q=1",
        }
        for row, value in expected.items():
            assert sheet.cell(row, 2).value == value, f"row {row}"
        assert sheet["B11"].data_type == "s"
        assert sheet["B13"].data_type == "d"
        assert sheet["B15"].data_type == "d"
        assert sheet["B16"].data_type == "d"


def test_types_fixture_number_formats() -> None:
    with rp.load_workbook(ASSETS / "types.xlsx", read_only=True) as wb:
        sheet = wb["Types"]
        assert sheet["B13"].number_format == "yyyy-mm-dd"
        assert sheet["B14"].number_format == "yyyy-mm-dd hh:mm:ss"
        assert sheet["B15"].number_format == "hh:mm:ss"
        assert sheet["B16"].number_format == "[h]:mm:ss"


def test_cached_formula_error_reads_as_error_text_in_data_only_mode() -> None:
    with rp.load_workbook(ASSETS / "types.xlsx", read_only=True, data_only=False) as wb:
        assert wb["Types"]["B18"].value == "=1/0"
    with rp.load_workbook(ASSETS / "types.xlsx", read_only=True, data_only=True) as wb:
        value = wb["Types"]["B18"].value
        assert value is None or value == "#DIV/0!"


# ---------------------------------------------------------------------------
# Input sources
# ---------------------------------------------------------------------------


def test_load_from_string_path() -> None:
    with rp.load_workbook(str(ASSETS / "basic.xlsx"), read_only=True) as wb:
        assert wb.sheetnames[0] == "Sheet1"


def test_load_from_pathlib_path() -> None:
    with rp.load_workbook(Path(ASSETS / "basic.xlsx"), read_only=True) as wb:
        assert wb["Sheet1"]["A1"].value == "id"


def test_load_from_bytes() -> None:
    data = (ASSETS / "basic.xlsx").read_bytes()
    with rp.load_workbook(data, read_only=True) as wb:
        assert wb["Sheet1"]["B2"].value == "Alice"


def test_load_from_bytearray_and_memoryview() -> None:
    data = bytearray((ASSETS / "basic.xlsx").read_bytes())
    with rp.load_workbook(data, read_only=True) as wb:
        assert wb["Sheet1"]["A2"].value == 1
    with rp.load_workbook(memoryview(data), read_only=True) as wb:
        assert wb["Sheet1"]["A2"].value == 1


def test_load_from_bytesio_file_like() -> None:
    buffer = io.BytesIO((ASSETS / "basic.xlsx").read_bytes())
    with rp.load_workbook(buffer, read_only=True) as wb:
        assert wb["Sheet1"]["A1"].value == "id"
    buffer.close()


def test_load_from_binary_file_object() -> None:
    with open(ASSETS / "basic.xlsx", "rb") as handle:
        wb = rp.load_workbook(handle, read_only=True)
        try:
            assert wb["Sheet1"]["A1"].value == "id"
        finally:
            wb.close()


def test_load_from_missing_path_raises_file_not_found(tmp_path: Path) -> None:
    with pytest.raises(FileNotFoundError):
        rp.load_workbook(tmp_path / "missing.xlsx", read_only=True)
    with pytest.raises(FileNotFoundError):
        rp.load_workbook(tmp_path / "missing.xlsx")


def test_load_invalid_sources(tmp_path: Path) -> None:
    with pytest.raises(ValueError):
        rp.load_workbook(b"", read_only=True)
    with pytest.raises(TypeError):
        rp.load_workbook(123, read_only=True)  # type: ignore[arg-type]
    with pytest.raises(TypeError):
        rp.load_workbook(io.StringIO("text"), read_only=True)  # type: ignore[arg-type]
    with pytest.raises(ValueError):
        rp.load_workbook(b"not an excel file", read_only=True)


def test_load_garbage_named_xlsx_raises_value_error(tmp_path: Path) -> None:
    bad = tmp_path / "bad.xlsx"
    bad.write_bytes(b"this is definitely not a zip archive")
    with pytest.raises(ValueError):
        rp.load_workbook(bad, read_only=True)


# ---------------------------------------------------------------------------
# ODS and default editable mode
# ---------------------------------------------------------------------------


def test_ods_fixture_is_supported() -> None:
    with rp.load_workbook(ASSETS / "minimal.ods", read_only=True) as wb:
        assert wb.sheetnames == ["Sheet1"]
        rows = list(wb["Sheet1"].iter_rows(values_only=True))
        assert rows == [("name", "value"), ("alpha", 12.5), ("beta", 7.0)]
        assert wb["Sheet1"].merged_cells.ranges == []
        assert wb["Sheet1"].hyperlinks == []


def test_native_reader_rejects_both_sources() -> None:
    with pytest.raises(ValueError):
        _core.NativeReader(path=str(ASSETS / "basic.xlsx"), data=b"abc")
    with pytest.raises(ValueError):
        _core.NativeReader()


def test_load_edit_default_returns_loaded_workbook() -> None:
    wb = rp.load_workbook(ASSETS / "basic.xlsx")
    try:
        assert isinstance(wb, rp.Workbook)
        assert wb.loaded is True
        assert wb.write_only is False
        assert wb.memory_mode == "standard"
        assert wb.sheetnames == ["Sheet1", "Empty", "Hidden"]
        assert wb["Sheet1"]["B2"].value == "Alice"
        assert wb["Sheet1"]["D8"].value == "=SUM(D2:D6)"
        assert wb["Hidden"].sheet_state == "hidden"
    finally:
        wb.close()


def test_load_edit_with_nonstandard_memory_mode_rejected() -> None:
    with pytest.raises(ValueError):
        rp.load_workbook(ASSETS / "basic.xlsx", memory_mode="low_memory")


def test_native_sheet_stats_helper() -> None:
    reader = _core.NativeReader(path=str(ASSETS / "formulas_cached.xlsx"))
    try:
        stats = reader.sheet_stats("Calc")
        assert stats["rows"] == 5
        assert stats["cols"] == 3
        assert stats["cells"] == 15
        assert stats["formula_count"] == 4
        assert stats["hyperlinks"] == 0
        with pytest.raises(KeyError):
            reader.sheet_stats("Nope")
    finally:
        reader.close()
