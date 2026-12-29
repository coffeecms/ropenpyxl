"""Round-trip editing tests for workbooks loaded with editable mode."""

from __future__ import annotations

import datetime as dt
import io
import zipfile
from pathlib import Path

import openpyxl
import pytest

import ropenpyxl as rp
from ropenpyxl.styles import PatternFill

from conftest import ASSETS


def _opx(data: bytes, data_only: bool = False):
    return openpyxl.load_workbook(io.BytesIO(data), data_only=data_only)


def _read(data: bytes, sheet: str, *, data_only: bool = False):
    with rp.load_workbook(data, read_only=True, data_only=data_only) as ro:
        return list(ro[sheet].iter_rows(values_only=True))


# ---------------------------------------------------------------------------
# Loading and reading in editable mode
# ---------------------------------------------------------------------------


def test_loaded_workbook_reads_values_lazily() -> None:
    wb = rp.load_workbook(ASSETS / "basic.xlsx")
    try:
        assert wb.loaded is True
        assert wb.sheetnames == ["Sheet1", "Empty", "Hidden"]
        sheet = wb["Sheet1"]
        assert sheet["A1"].value == "id"
        assert sheet["B2"].value == "Alice"
        assert sheet["C2"].value is True
        assert isinstance(sheet["E2"].value, dt.datetime)
        assert sheet["D8"].value == "=SUM(D2:D6)"
        assert sheet["F6"].value == "last"
        assert wb["Hidden"].sheet_state == "hidden"
        assert sheet.max_row == 9 and sheet.max_column == 6
        # Accessing a cell outside the used range creates an empty Python
        # cell (openpyxl-compatible) and expands the editable dimensions.
        assert sheet["Z99"].value is None
        assert sheet.max_row == 99 and sheet.max_column == 26
    finally:
        wb.close()


def test_loaded_workbook_native_fast_iteration_before_modification() -> None:
    wb = rp.load_workbook(ASSETS / "basic.xlsx")
    try:
        sheet = wb["Sheet1"]
        assert not sheet._dirty_coords
        rows = list(sheet.iter_rows(values_only=True))
        assert len(rows) == 9
        assert rows[1][:2] == (1, "Alice")
        assert rows[7][3] == "=SUM(D2:D6)"
        assert rows[8][0] == "=1+1"
        assert list(sheet.iter_rows(min_row=2, max_row=2, min_col=2, max_col=3, values_only=True)) == [
            ("Alice", True)
        ]
        assert list(sheet.values) == rows
    finally:
        wb.close()


def test_loaded_workbook_iteration_after_modification_mixes_native_and_python_cells() -> None:
    wb = rp.load_workbook(ASSETS / "basic.xlsx")
    try:
        sheet = wb["Sheet1"]
        cell = sheet["B2"]
        assert cell.value == "Alice"
        cell.value = "Alicia"
        assert sheet._dirty_coords
        rows = list(sheet.iter_rows(values_only=True))
        assert rows[1][1] == "Alicia"
        assert rows[1][0] == 1
        assert rows[2][1] == "Bob"
        assert rows[0][0] == "id"
        cols = list(sheet.iter_cols(min_row=1, max_row=3, min_col=2, max_col=2, values_only=True))
        assert cols == [("name", "Alicia", "Bob")]
    finally:
        wb.close()


def test_loaded_workbook_cells_and_append() -> None:
    wb = rp.load_workbook(ASSETS / "basic.xlsx")
    try:
        sheet = wb["Sheet1"]
        assert isinstance(sheet["A1"], rp.Cell)
        assert sheet.cell(1, 1) is sheet["A1"]
        assert "A1" in sheet
        matrix = sheet["A1:B2"]
        assert matrix[1][1].value == "Alice"
        sheet.append(["new", "row"])
        assert sheet["A10"].value == "new"
        assert sheet["B10"].value == "row"
        data = wb.to_bytes()
        rows = _read(data, "Sheet1")
        assert rows[9] == ("new", "row", None, None, None, None)
        assert rows[7][3] == "=SUM(D2:D6)"
    finally:
        wb.close()


def test_loaded_workbook_style_objects_loaded_lazily() -> None:
    wb = rp.load_workbook(ASSETS / "styled.xlsx")
    try:
        sheet = wb["Styled"]
        assert sheet["A3"].has_style is False
        header = sheet["A1"]
        assert header.font.name == "Arial" and header.font.bold is True
        assert header.fill.fgColor.rgb == "FFFFFF00"
        assert header.border.left.style == "thin"
        assert header.alignment.horizontal == "center"
        assert header.number_format == "@"
        assert header.protection.hidden is True
        assert sheet["D2"].value == "=B2*2"
        assert "A4:C4" in sheet.merged_cells
        assert [str(item) for item in sheet.merged_cells.ranges] == ["A4:C4"]
        assert wb["Hidden"].sheet_state == "hidden"
        assert wb["VeryHidden"].sheet_state == "veryHidden"
    finally:
        wb.close()


def test_loaded_workbook_properties_and_defined_names() -> None:
    wb = rp.load_workbook(ASSETS / "styled.xlsx")
    try:
        assert wb.properties.title == "Styled Fixture"
        assert wb.properties.creator == "ropenpyxl tests"
        assert wb.properties.keywords == "styles, fixtures"
        assert wb.defined_names == {"Rate": "Styled!$B$2"}
        assert "_xlnm._FilterDatabase" not in wb.defined_names
    finally:
        wb.close()


# ---------------------------------------------------------------------------
# Saving edits
# ---------------------------------------------------------------------------


def test_modify_values_and_save(asset_copy, tmp_path: Path) -> None:
    source = asset_copy("basic.xlsx")
    target = tmp_path / "modified.xlsx"
    wb = rp.load_workbook(source)
    sheet = wb["Sheet1"]
    sheet["B2"] = "Alicia"
    sheet["A2"] = 10
    sheet["D8"] = "=SUM(D2:D5)"
    sheet["F6"] = None
    wb.save(target)
    data = target.read_bytes()
    rows = _read(data, "Sheet1")
    assert rows[0] == ("id", "name", "active", "score", "joined", "note")
    assert rows[1][0] == 10 and rows[1][1] == "Alicia"
    assert rows[2][1] == "Bob"
    assert rows[3][3] == 75
    assert rows[5][5] is None
    assert rows[7][3] == "=SUM(D2:D5)"
    assert rows[8][0] == "=1+1"
    opx = _opx(data)
    assert opx["Sheet1"]["B2"].value == "Alicia"
    assert opx["Sheet1"]["D8"].value == "=SUM(D2:D5)"
    assert opx["Sheet1"]["F6"].value is None
    assert "Hidden" in opx.sheetnames


def test_modify_style_in_place_and_save(asset_copy) -> None:
    wb = rp.load_workbook(asset_copy("styled.xlsx"))
    sheet = wb["Styled"]
    sheet["B2"].font.bold = False
    sheet["B2"].font.italic = True
    sheet["B2"].fill = PatternFill("solid", fgColor="FFCCFF")
    sheet["C2"].number_format = "dd/mm/yyyy hh:mm"
    sheet["A1"].alignment.horizontal = "right"
    data = wb.to_bytes()
    opx = _opx(data)["Styled"]
    assert opx["B2"].font.bold is False
    assert opx["B2"].font.italic is True
    assert opx["B2"].fill.fgColor.rgb == "FFFFCCFF"
    assert opx["C2"].number_format == "dd/mm/yyyy hh:mm"
    assert opx["A1"].alignment.horizontal == "right"
    # Untouched cells keep their original formatting.
    assert opx["B2"].number_format == "#,##0.00"
    assert opx["B2"].font.color.rgb == "FF0055AA"
    assert opx["A1"].font.bold is True
    assert opx["A1"].fill.fgColor.rgb == "FFFFFF00"
    assert opx["D2"].value == "=B2*2"
    assert "A4:C4" in {str(r) for r in opx.merged_cells.ranges}


def test_add_styled_cells_beyond_original_bounds(asset_copy) -> None:
    wb = rp.load_workbook(asset_copy("basic.xlsx"))
    sheet = wb["Sheet1"]
    sheet["H1"] = "New"
    sheet["H1"].font.bold = True
    sheet["H1"].font.color = "red"
    sheet["H2"] = dt.date(2025, 3, 4)
    data = wb.to_bytes()
    with rp.load_workbook(data, read_only=True) as ro:
        out = ro["Sheet1"]
        assert out.max_column == 8 and out.max_row == 9
        assert out["H1"].value == "New"
        assert out["H1"].font.bold is True and out["H1"].font.color.rgb == "FFFF0000"
        assert out["H2"].value == dt.datetime(2025, 3, 4, 0, 0)
    opx = _opx(data)["Sheet1"]
    assert opx["H1"].value == "New"
    assert opx["H1"].font.bold is True
    assert opx["H2"].number_format == "yyyy-mm-dd"


def test_delete_and_clear_cells_on_loaded_sheet(asset_copy) -> None:
    wb = rp.load_workbook(asset_copy("styled.xlsx"))
    sheet = wb["Styled"]
    del sheet["B2"]
    sheet["C2"] = None
    sheet.clear_cell(6, 3)
    data = wb.to_bytes()
    opx = _opx(data)["Styled"]
    assert opx["B2"].value is None
    assert opx["B2"].font.bold is False
    assert opx["B2"].number_format == "General"
    assert opx["C2"].value is None
    assert opx["C6"].value is None
    assert opx["A1"].value == "Header"
    assert opx["A1"].font.bold is True


def test_add_sheet_and_save(asset_copy) -> None:
    wb = rp.load_workbook(asset_copy("basic.xlsx"))
    added = wb.create_sheet("Added")
    added["A1"] = "fresh"
    added["A1"].font.bold = True
    added.merge_cells("A3:B3")
    added["A3"] = "merged"
    data = wb.to_bytes()
    with rp.load_workbook(data, read_only=True) as ro:
        assert ro.sheetnames == ["Sheet1", "Empty", "Hidden", "Added"]
        assert ro["Added"]["A1"].value == "fresh"
        assert ro["Added"]["A1"].font.bold is True
        assert "A3:B3" in ro["Added"].merged_cells
        assert ro["Sheet1"]["B2"].value == "Alice"
    opx = _opx(data)
    assert opx.sheetnames == ["Sheet1", "Empty", "Hidden", "Added"]
    assert opx["Added"]["A1"].font.bold is True
    assert "A3:B3" in {str(r) for r in opx["Added"].merged_cells.ranges}


def test_insert_sheet_at_index_and_save(asset_copy) -> None:
    wb = rp.load_workbook(asset_copy("basic.xlsx"))
    wb.create_sheet("First", 0)["A1"] = "first"
    data = wb.to_bytes()
    with rp.load_workbook(data, read_only=True) as ro:
        assert ro.sheetnames == ["First", "Sheet1", "Empty", "Hidden"]
        assert ro["First"]["A1"].value == "first"
        assert ro["Sheet1"]["B2"].value == "Alice"
        assert ro["Hidden"]["A1"].value == "secret"


def test_remove_sheet_and_save(asset_copy) -> None:
    wb = rp.load_workbook(asset_copy("basic.xlsx"))
    wb.remove(wb["Hidden"])
    empty = wb["Empty"]
    wb.remove(empty)
    data = wb.to_bytes()
    with rp.load_workbook(data, read_only=True) as ro:
        assert ro.sheetnames == ["Sheet1"]
        assert ro["Sheet1"]["A1"].value == "id"


def test_rename_loaded_sheet_and_save(asset_copy) -> None:
    wb = rp.load_workbook(asset_copy("styled.xlsx"))
    wb["Styled"].title = "Renamed"
    data = wb.to_bytes()
    with rp.load_workbook(data, read_only=True) as ro:
        assert ro.sheetnames == ["Renamed", "Second", "Hidden", "VeryHidden"]
        sheet = ro["Renamed"]
        assert sheet["A1"].value == "Header"
        assert sheet["A1"].font.bold is True
        assert sheet["D2"].value == "=B2*2"
        assert "A4:C4" in sheet.merged_cells
        assert sheet.hyperlinks[0].target == "https://example.com"
    assert _opx(data)["Renamed"]["A1"].fill.fgColor.rgb == "FFFFFF00"


def test_rename_loaded_sheet_collision_rejected(asset_copy) -> None:
    wb = rp.load_workbook(asset_copy("basic.xlsx"))
    with pytest.raises(ValueError, match="already in use"):
        wb["Sheet1"].title = "empty"
    assert wb.sheetnames == ["Sheet1", "Empty", "Hidden"]


def test_data_only_save_replaces_formulas_with_cached_values() -> None:
    wb = rp.load_workbook(ASSETS / "formulas_cached.xlsx", data_only=True)
    sheet = wb["Calc"]
    assert sheet["C2"].value == 30
    assert sheet["C4"].value == "big"
    sheet["C5"] = 90
    data = wb.to_bytes()
    with rp.load_workbook(data, read_only=True, data_only=False) as ro:
        out = ro["Calc"]
        assert out["C2"].value == 30
        assert out["C3"].value == 60
        assert out["C4"].value == "big"
        assert out["C5"].value == 90
    assert _opx(data, data_only=True)["Calc"]["C3"].value == 60


def test_data_only_save_preserves_other_sheets_and_metadata() -> None:
    wb = rp.load_workbook(ASSETS / "styled.xlsx", data_only=True)
    data = wb.to_bytes()
    with rp.load_workbook(data, read_only=True) as ro:
        assert ro.sheetnames == ["Styled", "Second", "Hidden", "VeryHidden"]
        assert ro["Second"]["A1"].value == "second sheet value"
        assert ro["Styled"]["A1"].value == "Header"
        assert ro["Styled"]["D2"].value is None
        assert ro.properties.title == "Styled Fixture"
        assert "Rate" in ro.defined_names


def test_untouched_merges_and_hyperlinks_survive_loaded_save(asset_copy) -> None:
    wb = rp.load_workbook(asset_copy("styled.xlsx"))
    wb["Styled"]["B2"] = 2000
    data = wb.to_bytes()
    opx = _opx(data)["Styled"]
    assert "A4:C4" in {str(r) for r in opx.merged_cells.ranges}
    assert opx["A4"].value == "Merged Title"
    assert opx["A5"].value == "Example"
    assert opx["A5"].hyperlink.target == "https://example.com"
    with rp.load_workbook(data, read_only=True) as ro:
        sheet = ro["Styled"]
        assert [(link.ref, link.target) for link in sheet.hyperlinks] == [("A5", "https://example.com")]
        assert "A4:C4" in sheet.merged_cells


def test_adding_merge_on_loaded_sheet_keeps_existing_merge_text(asset_copy) -> None:
    wb = rp.load_workbook(asset_copy("styled.xlsx"))
    sheet = wb["Styled"]
    sheet.merge_cells("F1:G1")
    sheet["F1"] = "Second merge"
    sheet["F1"].font.bold = True
    data = wb.to_bytes()
    opx = _opx(data)["Styled"]
    assert {str(r) for r in opx.merged_cells.ranges} == {"A4:C4", "F1:G1"}
    assert opx["A4"].value == "Merged Title"
    assert opx["A4"].font.color.rgb == "FFFFFFFF"
    assert opx["F1"].value == "Second merge"
    assert opx["F1"].font.bold is True


def test_removing_merge_on_loaded_sheet_keeps_top_left_value(asset_copy) -> None:
    wb = rp.load_workbook(asset_copy("styled.xlsx"))
    sheet = wb["Styled"]
    sheet.unmerge_cells("A4:C4")
    data = wb.to_bytes()
    opx = _opx(data)["Styled"]
    assert len(opx.merged_cells.ranges) == 0
    assert opx["A4"].value == "Merged Title"
    assert opx["A4"].font.color.rgb == "FFFFFFFF"
    assert opx["A4"].fill.fgColor.rgb == "FF334E68"


def test_new_hyperlink_on_loaded_sheet(asset_copy) -> None:
    wb = rp.load_workbook(asset_copy("basic.xlsx"))
    sheet = wb["Sheet1"]
    sheet.write_url(9, 0, "https://example.org/new", None, "New Link", "tip")
    data = wb.to_bytes()
    with rp.load_workbook(data, read_only=True) as ro:
        links = ro["Sheet1"].hyperlinks
        assert len(links) == 1
        assert links[0].ref == "A10"
        assert links[0].target == "https://example.org/new"
        assert links[0].tooltip == "tip"
        assert ro["Sheet1"]["A10"].value == "New Link"


def test_new_image_on_loaded_sheet(asset_copy, logo_png: Path) -> None:
    wb = rp.load_workbook(asset_copy("basic.xlsx"))
    wb["Sheet1"].insert_image(11, 0, logo_png, {"x_scale": 1.5})
    data = wb.to_bytes()
    with zipfile.ZipFile(io.BytesIO(data)) as archive:
        assert any(name.startswith("xl/media/") for name in archive.namelist())
    opx = _opx(data)["Sheet1"]
    assert len(opx._images) == 1


def test_change_sheet_visibility_on_loaded_workbook(asset_copy) -> None:
    wb = rp.load_workbook(asset_copy("styled.xlsx"))
    wb["Hidden"].sheet_state = "visible"
    wb["Second"].sheet_state = "hidden"
    wb["VeryHidden"].sheet_state = "visible"
    data = wb.to_bytes()
    with rp.load_workbook(data, read_only=True) as ro:
        states = {sheet.title: sheet.sheet_state for sheet in ro}
        assert states == {
            "Styled": "visible",
            "Second": "hidden",
            "Hidden": "visible",
            "VeryHidden": "visible",
        }


def test_hiding_only_visible_sheet_raises(asset_copy) -> None:
    wb = rp.load_workbook(asset_copy("basic.xlsx"))
    wb["Sheet1"].sheet_state = "hidden"  # Empty is still visible
    wb["Empty"].sheet_state = "hidden"
    # The source also has a hidden "Hidden" sheet, so no sheet remains visible.
    with pytest.raises(ValueError, match="visible"):
        wb.to_bytes()


def test_active_sheet_persisted_from_loaded_workbook(asset_copy) -> None:
    wb = rp.load_workbook(asset_copy("styled.xlsx"))
    wb["Hidden"].sheet_state = "visible"
    wb.active = wb["Second"]
    data = wb.to_bytes()
    opx = _opx(data)
    assert opx.active.title == "Second"


def test_edit_properties_and_defined_names_and_save(asset_copy) -> None:
    wb = rp.load_workbook(asset_copy("basic.xlsx"))
    wb.properties.title = "Changed Title"
    wb.properties.subject = "Changed Subject"
    wb.properties.description = "Changed Description"
    wb.defined_names["Scores"] = "Sheet1!$D$2:$D$5"
    wb.defined_names["Extra"] = "Sheet1!$A$1"
    data = wb.to_bytes()
    with rp.load_workbook(data, read_only=True) as ro:
        assert ro.properties.title == "Changed Title"
        assert ro.properties.subject == "Changed Subject"
        assert ro.properties.description == "Changed Description"
        assert ro.defined_names["Scores"] == "Sheet1!$D$2:$D$5"
        assert ro.defined_names["Extra"] == "Sheet1!$A$1"
    opx = _opx(data)
    assert opx.properties.title == "Changed Title"
    assert set(opx.defined_names) == {"Scores", "Extra"}


def test_column_row_freeze_and_filter_settings_on_loaded_sheet(asset_copy) -> None:
    wb = rp.load_workbook(asset_copy("basic.xlsx"))
    sheet = wb["Sheet1"]
    sheet.column_dimensions["B"].width = 32
    sheet.row_dimensions[1].height = 30
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = "A1:F6"
    data = wb.to_bytes()
    opx = _opx(data)["Sheet1"]
    assert opx.column_dimensions["B"].width == pytest.approx(32.71, abs=0.05)
    assert opx.row_dimensions[1].height == pytest.approx(30, abs=0.3)
    assert opx.freeze_panes == "A2"
    assert opx.auto_filter.ref == "A1:F6"


def test_loaded_workbook_multiple_saves() -> None:
    wb = rp.load_workbook(ASSETS / "basic.xlsx")
    sheet = wb["Sheet1"]
    sheet["B2"] = "first"
    first = wb.to_bytes()
    sheet["B2"] = "second"
    sheet["C2"] = "extra"
    second = wb.to_bytes()
    assert _read(first, "Sheet1")[1][:3] == (1, "first", True)
    assert _read(second, "Sheet1")[1][:3] == (1, "second", "extra")
    assert _read(second, "Sheet1")[1][5] == "top"


def test_loaded_workbook_save_to_file_object_and_path(asset_copy, tmp_path: Path) -> None:
    wb = rp.load_workbook(asset_copy("basic.xlsx"))
    wb["Sheet1"]["A1"] = "changed"
    buffer = io.BytesIO()
    wb.save(buffer)
    assert _read(buffer.getvalue(), "Sheet1")[0][0] == "changed"
    target = tmp_path / "saved.xlsx"
    wb.save(target)
    assert _read(target.read_bytes(), "Sheet1")[0][0] == "changed"


def test_loaded_workbook_close_prevents_further_saves(asset_copy) -> None:
    wb = rp.load_workbook(asset_copy("basic.xlsx"))
    wb.close()
    wb.close()
    with pytest.raises(RuntimeError):
        wb.to_bytes()


def test_loaded_workbook_removing_all_sheets_cannot_be_saved(asset_copy) -> None:
    wb = rp.load_workbook(asset_copy("basic.xlsx"))
    for name in list(wb.sheetnames):
        wb.remove(wb[name])
    with pytest.raises(ValueError, match="at least one worksheet"):
        wb.to_bytes()


def test_loaded_empty_sheet_stays_empty(asset_copy) -> None:
    wb = rp.load_workbook(asset_copy("basic.xlsx"))
    data = wb.to_bytes()
    with rp.load_workbook(data, read_only=True) as ro:
        assert ro["Empty"].max_row == 0
        assert list(ro["Empty"].values) == []


def test_loaded_sheet_with_new_data_uses_python_style_objects(asset_copy) -> None:
    wb = rp.load_workbook(asset_copy("basic.xlsx"))
    sheet = wb["Sheet1"]
    sheet["C2"] = dt.datetime(2025, 5, 6, 7, 8, 9)
    assert sheet["C2"].number_format == "yyyy-mm-dd hh:mm:ss"
    sheet["C2"].font.bold = True
    data = wb.to_bytes()
    opx = _opx(data)["Sheet1"]
    assert opx["C2"].value == dt.datetime(2025, 5, 6, 7, 8, 9)
    assert opx["C2"].number_format == "yyyy-mm-dd hh:mm:ss"
    assert opx["C2"].font.bold is True
    assert opx["C6"].value is False


def test_loaded_sheet_append_mapping_after_modification(asset_copy) -> None:
    wb = rp.load_workbook(asset_copy("basic.xlsx"))
    sheet = wb["Sheet1"]
    sheet.append({"id": 6, "name": "Frank", "active": True, "score": 66.5, "joined": None, "note": "appended"})
    data = wb.to_bytes()
    rows = _read(data, "Sheet1")
    assert rows[9] == (6, "Frank", True, 66.5, None, "appended")
    assert rows[7][3] == "=SUM(D2:D6)"


def test_saved_loaded_workbook_is_valid_zip_and_has_no_filter_defined_name_error(asset_copy) -> None:
    wb = rp.load_workbook(asset_copy("styled.xlsx"))
    data = wb.to_bytes()
    with zipfile.ZipFile(io.BytesIO(data)) as archive:
        names = archive.namelist()
        assert "xl/workbook.xml" in names
        workbook_xml = archive.read("xl/workbook.xml").decode("utf-8")
        assert "_xlnm._FilterDatabase" not in workbook_xml
        assert 'name="Rate"' in workbook_xml
