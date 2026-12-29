"""Streaming / write-only workbook tests."""

from __future__ import annotations

import datetime as dt
import io
import zipfile
from pathlib import Path

import openpyxl
import pytest

import ropenpyxl as rp


def _opx(data: bytes):
    return openpyxl.load_workbook(io.BytesIO(data)).active


def _rows(data: bytes, data_only: bool = False):
    with rp.load_workbook(data, read_only=True, data_only=data_only) as ro:
        return list(ro.worksheets[0].values)


def test_write_only_workbook_starts_empty(tmp_path: Path) -> None:
    wb = rp.Workbook(write_only=True)
    assert wb.write_only is True
    assert wb.sheetnames == []
    assert wb.active is None
    assert wb.memory_mode == "low_memory"
    with pytest.raises(ValueError, match="at least one worksheet"):
        wb.to_bytes()
    assert wb.write_only is True
    assert wb.loaded is False
    assert "write_only" in repr(wb)
    assert wb.active is None
    sheet = wb.add_worksheet("S")
    assert isinstance(sheet, rp.WriteOnlyWorksheet)
    assert sheet.index == 0
    assert repr(sheet) == "<WriteOnlyWorksheet 'S'>"
    wb.save(tmp_path / "empty.xlsx")
    assert (tmp_path / "empty.xlsx").stat().st_size > 0


def test_add_worksheet_and_title_validation() -> None:
    wb = rp.Workbook(write_only=True)
    first = wb.add_worksheet("Data")
    second = wb.create_sheet("More")
    assert wb.sheetnames == ["Data", "More"]
    assert wb["Data"] is first and wb["more"] is second
    assert first.title == "Data" and first.name == "Data"
    with pytest.raises(ValueError, match="already in use"):
        wb.add_worksheet("data")
    with pytest.raises(ValueError):
        wb.add_worksheet("Bad/Name")
    first.title = "Renamed"
    assert first.title == "Renamed"
    assert wb.sheetnames == ["Renamed", "More"]
    first.name = "Final"
    assert first.title == "Final"
    with pytest.raises(NotImplementedError):
        wb.create_sheet("Middle", 0)
    with pytest.raises(NotImplementedError):
        wb.remove(first)


def test_appended_sheet_can_be_inserted_only_at_end() -> None:
    wb = rp.Workbook(write_only=True)
    wb.add_worksheet("A")
    wb.create_sheet("B", 1)
    assert wb.sheetnames == ["A", "B"]
    wb.create_sheet("C", None)


def test_memory_mode_validation() -> None:
    with pytest.raises(ValueError, match="memory_mode"):
        rp.Workbook(write_only=True, memory_mode="turbo")
    with pytest.raises(ValueError, match="memory_mode"):
        rp.Workbook(memory_mode="turbo")


def test_read_operations_raise_not_implemented() -> None:
    wb = rp.Workbook(write_only=True)
    ws = wb.add_worksheet("S")
    with pytest.raises(NotImplementedError):
        _ = ws["A1"]
    with pytest.raises(NotImplementedError):
        ws.cell(1, 1)
    with pytest.raises(NotImplementedError):
        ws.iter_rows()
    with pytest.raises(NotImplementedError):
        ws.iter_cols()
    with pytest.raises(NotImplementedError):
        _ = ws.values


def test_cell_setter_and_setitem_write_immediately() -> None:
    wb = rp.Workbook(write_only=True)
    ws = wb.add_worksheet("S")
    ws["A1"] = "via setitem"
    ws.cell(2, 1, "via cell")
    ws.cell(row=3, column=2, value=42)
    assert ws.max_row == 3 and ws.max_column == 2
    data = wb.to_bytes()
    assert _rows(data)[0][0] == "via setitem"
    assert _rows(data)[1][0] == "via cell"
    assert _rows(data)[2][1] == 42


def test_write_and_write_row_and_column() -> None:
    wb = rp.Workbook(write_only=True)
    ws = wb.add_worksheet("S")
    ws.write(0, 0, "a")
    ws.write(0, 1, 1)
    assert ws.write_row(1, 0, ["b", 2, True]) == 3
    assert ws.write_row(2, 1, ["offset"]) == 1
    assert ws.write_column(3, 0, ["c", "d"]) == 2
    ws.write_string(5, 0, "=literal")
    ws.write_number(5, 1, 3.5)
    ws.write_boolean(5, 2, False)
    ws.write_formula(5, 3, "=B6*2", None, 7)
    ws.write_datetime(5, 4, dt.date(2024, 1, 2))
    ws.write_blank(5, 5, None, None)
    ws.write_url(5, 6, "https://example.com", None, "Site", "tip")
    data = wb.to_bytes()
    rows = _rows(data)
    assert rows[0][:2] == ("a", 1)
    assert rows[1][:3] == ("b", 2, True)
    assert rows[2][1] == "offset"
    assert rows[3][0] == "c" and rows[4][0] == "d"
    assert rows[5][0] == "=literal"
    assert rows[5][1] == 3.5
    assert rows[5][2] is False
    assert rows[5][3] == "=B6*2"
    assert rows[5][4] == dt.datetime(2024, 1, 2, 0, 0)
    assert rows[5][6] == "Site"
    assert _rows(data, data_only=True)[5][3] == 7
    assert _opx(data)["A6"].value == "=literal"
    assert _opx(data)["F6"].value is None


def test_write_number_and_boolean_validate() -> None:
    wb = rp.Workbook(write_only=True)
    ws = wb.add_worksheet("S")
    with pytest.raises(TypeError):
        ws.write_number(0, 0, True)
    with pytest.raises(TypeError):
        ws.write_number(0, 0, "5")
    with pytest.raises(TypeError):
        ws.write_boolean(0, 0, 1)
    with pytest.raises(ValueError):
        ws.write_url(0, 0, "")
    with pytest.raises(ValueError):
        ws.write_formula(0, 0, "=")


def test_append_and_append_rows() -> None:
    wb = rp.Workbook(write_only=True)
    ws = wb.add_worksheet("S")
    ws.append(["h1", "h2"])
    ws.append([1, 2])
    ws.append_rows(([i, i * i] for i in range(3, 6)))
    assert ws.max_row == 5
    assert ws.max_column == 2
    data = wb.to_bytes()
    assert _rows(data) == [("h1", "h2"), (1, 2), (3, 9), (4, 16), (5, 25)]


def test_append_with_format_and_row_height_before_data() -> None:
    wb = rp.Workbook(write_only=True)
    ws = wb.add_worksheet("S")
    fmt = wb.add_format({"bold": True, "bg_color": "#DDEEFF"})
    ws.set_row(0, 26)
    ws.append(["header"], format=fmt)
    ws.append([1])
    data = wb.to_bytes()
    opx = _opx(data)
    assert opx["A1"].value == "header"
    assert opx["A1"].font.bold is True
    assert opx["A1"].fill.fgColor.rgb == "FFDDEEFF"
    assert opx["A2"].font.bold is False
    assert opx.row_dimensions[1].height == pytest.approx(26, abs=0.3)


def test_append_rows_with_format() -> None:
    wb = rp.Workbook(write_only=True)
    ws = wb.add_worksheet("S")
    fmt = wb.add_format({"font_color": "red", "num_format": "0.0"})
    count = ws.append_rows(([i, i / 2] for i in range(1, 4)), format=fmt)
    assert count == 3
    opx = _opx(wb.to_bytes())
    assert opx["A1"].font.color.rgb == "FFFF0000"
    assert opx["B3"].number_format == "0.0"
    assert opx["B3"].value == 1.5


def test_formula_string_auto_detection_in_bulk_writes() -> None:
    wb = rp.Workbook(write_only=True)
    ws = wb.add_worksheet("S")
    ws.write(0, 0, 4)
    ws.write_row(1, 0, ["=A1*2", "text", "=A1+1"])
    ws.append_rows([["=SUM(A1:A2)"]])
    data = wb.to_bytes()
    rows = _rows(data)
    assert rows[1] == ("=A1*2", "text", "=A1+1")
    assert rows[2][0] == "=SUM(A1:A2)"
    opx = _opx(data)
    assert opx["A2"].value == "=A1*2"
    assert opx["B2"].value == "text"


def test_write_only_merge_range_string_and_number() -> None:
    wb = rp.Workbook(write_only=True)
    ws = wb.add_worksheet("S")
    fmt = wb.add_format({"bold": True, "align": "center", "bg_color": "#EEEEEE"})
    ws.merge_range(0, 0, 0, 2, "Merged", fmt)
    ws.merge_range(1, 0, 2, 1, 99)
    ws.merge_cells("A4:B4")
    data = wb.to_bytes()
    opx = _opx(data)
    assert {str(r) for r in opx.merged_cells.ranges} == {"A1:C1", "A2:B3", "A4:B4"}
    assert opx["A1"].value == "Merged"
    assert opx["A1"].font.bold is True
    assert opx["A2"].value == 99
    assert ws.max_row == 4 and ws.max_column == 3


def test_write_only_merge_validation() -> None:
    wb = rp.Workbook(write_only=True)
    ws = wb.add_worksheet("S")
    with pytest.raises(ValueError):
        ws.merge_range(0, 0, 0, 0, "single")
    with pytest.raises(ValueError):
        ws.merge_cells("A1:A1")
    with pytest.raises(ValueError):
        ws.merge_range(-1, 0, 0, 1, "x")


@pytest.mark.parametrize("mode", ["standard", "low_memory", "constant_memory"])
def test_all_memory_modes_roundtrip(mode: str) -> None:
    wb = rp.Workbook(write_only=True, memory_mode=mode)
    assert wb.memory_mode == mode
    ws = wb.add_worksheet("S")
    ws.append(["id", "name", "score", "when"])
    rows = [[i, f"row-{i}", i * 1.5, dt.date(2024, 1, 1) + dt.timedelta(days=i)] for i in range(1, 51)]
    assert ws.append_rows(rows) == 50
    data = wb.to_bytes()
    out = _rows(data)
    assert len(out) == 51
    assert out[1] == (1, "row-1", 1.5, dt.datetime(2024, 1, 2, 0, 0))
    assert out[50][0] == 50
    assert _opx(data)["B51"].value == "row-50"


@pytest.mark.parametrize("mode", ["standard", "low_memory", "constant_memory"])
def test_sheet_setup_before_data_in_all_modes(mode: str) -> None:
    wb = rp.Workbook(write_only=True, memory_mode=mode)
    ws = wb.add_worksheet("Setup")
    ws.set_column(0, 0, 22)
    ws.set_column(1, 1, None, wb.add_format({"num_format": "0.00%"}), {"hidden": True})
    ws.set_row(0, 24)
    ws.freeze_panes(1, 0)
    ws.append(["Label", "Rate"])
    ws.append(["Value", 0.25])
    data = wb.to_bytes()
    opx = _opx(data)
    assert opx.freeze_panes == "A2"
    assert opx.column_dimensions["A"].width == pytest.approx(22.71, abs=0.05)
    assert opx.column_dimensions["B"].hidden is True
    assert opx.row_dimensions[1].height == pytest.approx(24, abs=0.3)
    assert opx["B2"].value == 0.25


def test_sheet_state_tab_color_zoom_gridlines_rtl() -> None:
    wb = rp.Workbook(write_only=True)
    ws = wb.add_worksheet("S")
    ws.append(["x"])
    assert ws.sheet_state == "visible"
    ws.sheet_state = "visible"
    with pytest.raises(ValueError):
        ws.sheet_state = "invisible"
    ws.set_tab_color("yellow")
    assert ws.tab_color == "FFFFFF00"
    assert ws.sheet_properties.tabColor == rp.Color("FFFFFF00")
    ws.sheet_properties.tabColor = "red"
    assert ws.tab_color == "FFFF0000"
    assert ws.tab_color == "FFFF0000"
    ws.set_zoom(120)
    assert ws.sheet_view.zoomScale == 120
    ws.sheet_view.zoomScale = 110
    assert ws._zoom == 110
    with pytest.raises(ValueError):
        ws.set_zoom(401)
    assert ws.sheet_view.showGridLines is True
    ws.sheet_view.showGridLines = False
    assert ws.sheet_view.showGridLines is False
    ws.hide_gridlines(0)
    assert ws.sheet_view.showGridLines is True
    ws.hide_gridlines(1)
    assert ws.sheet_view.showGridLines is False
    ws.set_right_to_left(True)
    data = wb.to_bytes()
    ro = rp.load_workbook(data, read_only=True)
    try:
        assert ro.worksheets[0].sheet_state == "visible"
    finally:
        ro.close()
    opx = openpyxl.load_workbook(io.BytesIO(data)).active
    assert opx.sheet_view.showGridLines is False
    assert opx.sheet_view.zoomScale == 110
    assert opx.sheet_view.rightToLeft is True


def test_hidden_and_very_hidden_sheets_write_only() -> None:
    wb = rp.Workbook(write_only=True)
    visible = wb.add_worksheet("Visible")
    visible.append(["ok"])
    hidden = wb.add_worksheet("Hidden")
    hidden.append(["secret"])
    hidden.hide()
    very = wb.add_worksheet("Very")
    very.append(["deep secret"])
    very.very_hidden()
    data = wb.to_bytes()
    with rp.load_workbook(data, read_only=True) as ro:
        assert [(s.title, s.sheet_state) for s in ro] == [
            ("Visible", "visible"),
            ("Hidden", "hidden"),
            ("Very", "veryHidden"),
        ]


def test_write_only_all_hidden_raises() -> None:
    wb = rp.Workbook(write_only=True)
    ws = wb.add_worksheet("Only")
    ws.hide()
    with pytest.raises(ValueError, match="visible"):
        wb.to_bytes()


def test_freeze_panes_write_only_variants() -> None:
    wb = rp.Workbook(write_only=True)
    ws = wb.add_worksheet("S")
    ws.freeze_panes(1, 1)
    assert ws.freeze_panes == "B2"
    assert str(ws.freeze_panes) == "B2"
    assert bool(ws.freeze_panes) is True
    ws.append(["x"])
    data = wb.to_bytes()
    assert _opx(data).freeze_panes == "B2"


def test_freeze_panes_clear_write_only() -> None:
    wb = rp.Workbook(write_only=True)
    ws = wb.add_worksheet("S")
    ws.append(["x"])
    ws.freeze_panes(0, 0)
    assert ws.freeze_panes == ""
    data = wb.to_bytes()
    assert _opx(data).freeze_panes is None


def test_autofilter_write_only() -> None:
    wb = rp.Workbook(write_only=True)
    ws = wb.add_worksheet("S")
    ws.autofilter(0, 0, 2, 1)
    assert ws.auto_filter.ref == "A1:B3"
    ws.append(["h1", "h2"])
    ws.append([1, 2])
    ws.append([3, 4])
    data = wb.to_bytes()
    assert _opx(data).auto_filter.ref == "A1:B3"


def test_autofilter_ref_write_only() -> None:
    wb = rp.Workbook(write_only=True)
    ws = wb.add_worksheet("S")
    ws.append(["h1", "h2"])
    ws.auto_filter.ref = "A1:B1"
    assert ws.auto_filter.ref == "A1:B1"
    with pytest.raises(TypeError):
        ws.auto_filter.ref = 123
    data = wb.to_bytes()
    assert _opx(data).auto_filter.ref == "A1:B1"


def test_write_only_active_sheet_and_properties_and_names() -> None:
    wb = rp.Workbook(write_only=True)
    first = wb.add_worksheet("First")
    second = wb.add_worksheet("Second")
    first.append(["first"])
    second.append(["second"])
    second.activate()
    assert wb.active is second
    wb.properties.title = "Write Only Title"
    wb.properties.creator = "WO Author"
    wb.properties.description = "WO Description"
    wb.properties.keywords = "wo,test"
    wb.properties.subject = "WO Subject"
    wb.properties.category = "WO Cat"
    wb.properties.status = "Final"
    wb.properties.company = "WO Co"
    wb.properties.manager = "WO Manager"
    wb.define_name("FirstCell", "First!$A$1")
    data = wb.to_bytes()
    opx = openpyxl.load_workbook(io.BytesIO(data))
    assert opx.active.title == "Second"
    assert opx.properties.title == "Write Only Title"
    assert opx.properties.creator == "WO Author"
    assert opx.properties.subject == "WO Subject"
    assert opx.properties.description == "WO Description"
    assert opx.properties.keywords == "wo,test"
    assert opx.properties.category == "WO Cat"
    assert "FirstCell" in opx.defined_names
    with rp.load_workbook(data, read_only=True) as ro:
        assert ro.properties.title == "Write Only Title"
        assert ro.defined_names["FirstCell"] == "First!$A$1"


def test_write_only_default_row_height() -> None:
    wb = rp.Workbook(write_only=True)
    ws = wb.add_worksheet("S")
    ws.set_default_row(21)
    with pytest.raises(ValueError):
        ws.set_default_row(-1)
    ws.append(["x"])
    data = wb.to_bytes()
    assert _opx(data).sheet_format.defaultRowHeight == pytest.approx(20.75, abs=0.6)


def test_write_only_set_column_and_row_validation() -> None:
    wb = rp.Workbook(write_only=True)
    ws = wb.add_worksheet("S")
    with pytest.raises(ValueError):
        ws.set_column(-1, 1)
    with pytest.raises(ValueError):
        ws.set_column(3, 1)
    with pytest.raises(ValueError):
        ws.set_column(0, 16384)
    with pytest.raises(ValueError):
        ws.set_row(-1)
    with pytest.raises(ValueError):
        ws.set_row(1_048_576)


def test_write_only_insert_image(logo_png: Path, tmp_path: Path) -> None:
    wb = rp.Workbook(write_only=True)
    ws = wb.add_worksheet("S")
    ws.insert_image(0, 0, logo_png, {"x_scale": 2.0, "y_scale": 2.0, "x_offset": 1, "y_offset": 1})
    ws.insert_image(3, 0, logo_png)
    with pytest.raises(FileNotFoundError):
        ws.insert_image(0, 0, tmp_path / "missing.png")
    data = wb.to_bytes()
    with zipfile.ZipFile(io.BytesIO(data)) as archive:
        # Identical image sources are stored once in the package and reused.
        assert len([n for n in archive.namelist() if n.startswith("xl/media/")]) == 1
    assert len(_opx(data)._images) == 2


def test_write_only_after_save_is_closed() -> None:
    wb = rp.Workbook(write_only=True)
    ws = wb.add_worksheet("S")
    ws.append(["x"])
    wb.save(io.BytesIO())
    assert wb.write_only is True
    with pytest.raises(RuntimeError):
        wb.save(io.BytesIO())
    with pytest.raises(RuntimeError):
        ws.append(["y"])
    with pytest.raises(RuntimeError):
        ws.write(1, 0, "y")
    with pytest.raises(RuntimeError):
        ws["A1"] = "y"
    with pytest.raises(RuntimeError):
        ws.cell(1, 1, value="y")
    with pytest.raises(RuntimeError):
        ws.set_tab_color("red") if False else None
        ws.title = "Changed"
    with pytest.raises(RuntimeError):
        wb.add_worksheet("New")


def test_write_only_context_manager_does_not_autosave() -> None:
    wb = rp.Workbook(write_only=True)
    with wb as entered:
        assert entered is wb
        ws = entered.add_worksheet("S")
        ws.append(["x"])
    with pytest.raises(RuntimeError):
        wb.save(io.BytesIO())


def test_write_only_to_bytes_and_file_objects(tmp_path: Path) -> None:
    wb = rp.Workbook(write_only=True)
    ws = wb.add_worksheet("S")
    ws.append(["bytes"])
    data = wb.to_bytes()
    assert _rows(data) == [("bytes",)]
    wb.close()
    with pytest.raises(RuntimeError):
        wb.to_bytes()

    wb2 = rp.Workbook(write_only=True)
    ws2 = wb2.add_worksheet("S")
    ws2.append(["file object"])
    buffer = io.BytesIO()
    wb2.save(buffer)
    assert _rows(buffer.getvalue()) == [("file object",)]

    wb3 = rp.Workbook(write_only=True)
    ws3 = wb3.add_worksheet("S")
    ws3.append(["path"])
    target = tmp_path / "wo.xlsx"
    wb3.save(target)
    assert _rows(target.read_bytes()) == [("path",)]


def test_write_only_shared_format_object_reuse() -> None:
    wb = rp.Workbook(write_only=True)
    ws = wb.add_worksheet("S")
    fmt = wb.add_format({"bold": True, "num_format": "#,##0.00"})
    ws.write_row(0, 0, [1, 2, 3], fmt)
    ws.write_row(1, 0, [4, 5, 6], fmt)
    opx = _opx(wb.to_bytes())
    assert opx["A1"].number_format == "#,##0.00"
    assert opx["C2"].font.bold is True


def test_write_only_large_streaming_rows() -> None:
    wb = rp.Workbook(write_only=True, memory_mode="low_memory")
    ws = wb.add_worksheet("Big")
    ws.append(["id", "value", "text"])
    rows = ([i, i * 0.5, f"row-{i}"] for i in range(1, 5001))
    assert ws.append_rows(rows) == 5000
    assert ws.max_row == 5001
    data = wb.to_bytes()
    with rp.load_workbook(data, read_only=True) as ro:
        sheet = ro["Big"]
        assert sheet.max_row == 5001
        first = next(sheet.iter_rows(min_row=2, max_row=2, values_only=True))
        assert first == (1, 0.5, "row-1")
        last = next(sheet.iter_rows(min_row=5001, max_row=5001, values_only=True))
        assert last == (5000, 2500.0, "row-5000")


def test_write_only_temp_dir_option(tmp_path: Path) -> None:
    temp_dir = tmp_path / "spool"
    temp_dir.mkdir()
    wb = rp.Workbook(write_only=True, memory_mode="low_memory", temp_dir=temp_dir)
    ws = wb.add_worksheet("S")
    ws.append_rows(([i] for i in range(1, 11)))
    data = wb.to_bytes()
    assert len(_rows(data)) == 10
    assert temp_dir.exists()
