"""End-to-end formatting, formula, merge, link and image fidelity tests."""

from __future__ import annotations

import datetime as dt
import io
import zipfile
from pathlib import Path

import openpyxl
import pytest

import ropenpyxl as rp
from ropenpyxl.styles import Alignment, Border, Font, PatternFill, Protection, Side

from conftest import ASSETS


def _opx(wb: rp.Workbook) -> openpyxl.worksheet.worksheet.Worksheet:
    data = wb.to_bytes()
    return openpyxl.load_workbook(io.BytesIO(data)).active


def _ours(wb: rp.Workbook):
    return rp.load_workbook(wb.to_bytes(), read_only=True)


# ---------------------------------------------------------------------------
# Fonts
# ---------------------------------------------------------------------------


def test_full_font_roundtrip() -> None:
    wb = rp.Workbook()
    ws = wb.active
    ws["A1"] = "Styled"
    ws["A1"].font = Font(
        name="Georgia",
        size=15,
        bold=True,
        italic=True,
        underline="single",
        strike=True,
        color="#123456",
    )
    opx = _opx(wb)
    font = opx["A1"].font
    assert font.name == "Georgia"
    assert font.size == 15
    assert font.bold is True
    assert font.italic is True
    assert font.underline == "single"
    assert font.strike is True
    assert font.color.rgb == "FF123456"
    with _ours(wb) as ro:
        cell = ro.worksheets[0]["A1"]
        assert cell.font.name == "Georgia"
        assert cell.font.bold and cell.font.italic
        assert cell.font.color.rgb == "FF123456"


@pytest.mark.parametrize(
    "underline", ["single", "double", "singleAccounting", "doubleAccounting"]
)
def test_underline_variants(underline: str) -> None:
    wb = rp.Workbook()
    ws = wb.active
    ws["A1"] = underline
    ws["A1"].font = Font(underline=underline)
    opx = _opx(wb)
    assert opx["A1"].font.underline == underline


def test_font_setters_and_format_object() -> None:
    wb = rp.Workbook()
    ws = wb.active
    ws["A1"] = "one"
    ws["A1"].font.bold = True
    ws["A1"].font.italic = True
    ws["A1"].font.color = "red"
    fmt = wb.add_format({"font_name": "Courier New", "font_size": 11, "font_strikeout": True})
    ws.write(1, 0, "two", fmt)
    data = wb.to_bytes()
    opx = openpyxl.load_workbook(io.BytesIO(data)).active
    assert opx["A1"].font.bold is True
    assert opx["A1"].font.italic is True
    assert opx["A1"].font.color.rgb == "FFFF0000"
    assert opx["A2"].font.name == "Courier New"
    assert opx["A2"].font.strike is True


# ---------------------------------------------------------------------------
# Fills
# ---------------------------------------------------------------------------


def test_solid_fill_roundtrip() -> None:
    wb = rp.Workbook()
    ws = wb.active
    ws["A1"] = "x"
    ws["A1"].fill = PatternFill("solid", fgColor="#FFFF00")
    ws["A2"] = "y"
    ws["A2"].fill = PatternFill(fill_type="solid", start_color="00FF00")
    opx = _opx(wb)
    assert opx["A1"].fill.patternType == "solid"
    assert opx["A1"].fill.fgColor.rgb == "FFFFFF00"
    assert opx["A2"].fill.patternType == "solid"
    assert opx["A2"].fill.fgColor.rgb == "FF00FF00"
    with _ours(wb) as ro:
        assert ro.worksheets[0]["A1"].fill.fgColor.rgb == "FFFFFF00"
        assert ro.worksheets[0]["A1"].fill.bgColor.rgb is None


def test_patterned_fill_roundtrip() -> None:
    wb = rp.Workbook()
    ws = wb.active
    ws["A1"] = "x"
    ws["A1"].fill = PatternFill("darkGrid", fgColor="white", bgColor="red")
    fmt = wb.add_format({"pattern": 17, "bg_color": "blue", "fg_color": "yellow"})
    ws.write(1, 0, "y", fmt)
    opx = _opx(wb)
    assert opx["A1"].fill.patternType == "darkGrid"
    assert opx["A1"].fill.fgColor.rgb == "FFFFFFFF"
    assert opx["A1"].fill.bgColor.rgb == "FFFF0000"
    assert opx["A2"].fill.patternType == "gray125"


def test_fill_setter_via_format_and_cell() -> None:
    wb = rp.Workbook()
    ws = wb.active
    ws["A1"] = 1
    ws["A1"].fill = PatternFill("solid", fg_color="red")
    ws["A2"] = 2
    ws["A2"].fill = wb.add_format({"bg_color": "green"}).to_spec()["fill"]
    opx = _opx(wb)
    assert opx["A1"].fill.fgColor.rgb == "FFFF0000"
    assert opx["A2"].fill.fgColor.rgb == "FF008000"


# ---------------------------------------------------------------------------
# Borders
# ---------------------------------------------------------------------------


def test_border_all_sides_and_colors() -> None:
    wb = rp.Workbook()
    ws = wb.active
    ws["A1"] = "x"
    ws["A1"].border = Border(
        left=Side("thin", "red"),
        right=Side("medium", "blue"),
        top=Side("dashed", "green"),
        bottom=Side("double", "black"),
    )
    opx = _opx(wb)
    border = opx["A1"].border
    assert border.left.style == "thin" and border.left.color.rgb == "FFFF0000"
    assert border.right.style == "medium" and border.right.color.rgb == "FF0000FF"
    assert border.top.style == "dashed" and border.top.color.rgb == "FF008000"
    assert border.bottom.style == "double" and border.bottom.color.rgb == "FF000000"


@pytest.mark.parametrize(
    ("style", "expected"),
    [
        ("thin", "thin"),
        ("medium", "medium"),
        ("dashed", "dashed"),
        ("dotted", "dotted"),
        ("thick", "thick"),
        ("double", "double"),
        ("hair", "hair"),
        ("mediumDashed", "mediumDashed"),
        ("dashDot", "dashDot"),
        ("dashDotDot", "dashDotDot"),
        ("slantDashDot", "slantDashDot"),
    ],
)
def test_border_style_variants(style: str, expected: str) -> None:
    wb = rp.Workbook()
    ws = wb.active
    ws["A1"] = "x"
    ws["A1"].border = Border(left=Side(style))
    opx = _opx(wb)
    assert opx["A1"].border.left.style == expected


def test_border_via_format_object() -> None:
    wb = rp.Workbook()
    ws = wb.active
    fmt = wb.add_format({"border": 1, "border_color": "#FF00FF", "bottom": 6, "bottom_color": "red"})
    ws.write(0, 0, "x", fmt)
    opx = _opx(wb)
    border = opx["A1"].border
    assert border.left.style == "thin" and border.left.color.rgb == "FFFF00FF"
    assert border.top.style == "thin"
    assert border.bottom.style == "double" and border.bottom.color.rgb == "FFFF0000"


def test_diagonal_border_read_back() -> None:
    wb = rp.Workbook()
    ws = wb.active
    ws["A1"] = "x"
    ws["A1"].border = Border(diagonal=Side("thin", "red"))
    opx = _opx(wb)
    assert opx["A1"].border.diagonal.style == "thin"
    assert opx["A1"].border.diagonal.color.rgb == "FFFF0000"


# ---------------------------------------------------------------------------
# Alignment
# ---------------------------------------------------------------------------


@pytest.mark.parametrize(
    "horizontal",
    ["left", "center", "right", "fill", "justify", "distributed", "centerContinuous"],
)
def test_horizontal_alignment_variants(horizontal: str) -> None:
    wb = rp.Workbook()
    ws = wb.active
    ws["A1"] = "x"
    ws["A1"].alignment = Alignment(horizontal=horizontal)
    opx = _opx(wb)
    assert opx["A1"].alignment.horizontal == horizontal


@pytest.mark.parametrize(
    ("vertical", "expected"),
    [("top", "top"), ("center", "center"), ("bottom", None), ("justify", "justify"), ("distributed", "distributed")],
)
def test_vertical_alignment_variants(vertical: str, expected: str | None) -> None:
    wb = rp.Workbook()
    ws = wb.active
    ws["A1"] = "x"
    ws["A1"].alignment = Alignment(vertical=vertical)
    opx = _opx(wb)
    # Bottom is Excel's implicit default and is omitted from the XML.
    assert opx["A1"].alignment.vertical == expected
    with _ours(wb) as ro:
        ours = ro.worksheets[0]["A1"].alignment.vertical
        assert ours == (None if expected is None else expected)


def test_alignment_wrap_indent_shrink_rotation() -> None:
    wb = rp.Workbook()
    ws = wb.active
    ws["A1"] = "wrapped"
    ws["A1"].alignment = Alignment(horizontal="left", vertical="top", wrap_text=True, indent=2)
    ws["A2"] = "shrunk"
    ws["A2"].alignment = Alignment(horizontal="right", shrink_to_fit=True)
    ws["A3"] = "rotated"
    ws["A3"].alignment = Alignment(horizontal="center", text_rotation=45)
    ws["A4"] = "clockwise"
    ws["A4"].alignment = Alignment(text_rotation=-30)
    opx = _opx(wb)
    assert opx["A1"].alignment.wrapText is True
    assert opx["A1"].alignment.indent == 2
    assert opx["A1"].alignment.horizontal == "left"
    assert opx["A1"].alignment.vertical == "top"
    assert opx["A2"].alignment.shrinkToFit is True
    assert opx["A2"].alignment.horizontal == "right"
    assert opx["A3"].alignment.textRotation == 45
    assert opx["A3"].alignment.horizontal == "center"
    assert opx["A4"].alignment.textRotation == 120


def test_stacked_text_rotation() -> None:
    wb = rp.Workbook()
    ws = wb.active
    ws["A1"] = "vertical"
    ws["A1"].alignment = Alignment(text_rotation=255)
    fmt = wb.add_format({"rotation": 270})
    ws.write(1, 0, "vertical2", fmt)
    opx = _opx(wb)
    assert opx["A1"].alignment.textRotation == 255
    assert opx["A2"].alignment.textRotation == 255
    with _ours(wb) as ro:
        stacked = ro.worksheets[0]["A1"].alignment
        assert stacked.stacked is True
        assert stacked.rotation == 255


def test_alignment_via_format_keys() -> None:
    wb = rp.Workbook()
    ws = wb.active
    fmt = wb.add_format({"align": "left", "valign": "vcenter", "text_wrap": True, "indent": 2})
    ws.write(0, 0, "x", fmt)
    opx = _opx(wb)
    align = opx["A1"].alignment
    assert align.horizontal == "left"
    assert align.vertical == "center"
    assert align.wrapText is True
    assert align.indent == 2


# ---------------------------------------------------------------------------
# Number formats and protection
# ---------------------------------------------------------------------------


@pytest.mark.parametrize(
    "number_format",
    ["#,##0.00", "0.00%", "$#,##0.00", "yyyy-mm-dd", "hh:mm:ss", "[h]:mm:ss", "000000", "General", "@"],
)
def test_number_formats_roundtrip(number_format: str) -> None:
    wb = rp.Workbook()
    ws = wb.active
    ws["A1"] = 1234.5
    ws["A1"].number_format = number_format
    opx = _opx(wb)
    assert opx["A1"].number_format == number_format
    with _ours(wb) as ro:
        assert ro.worksheets[0]["A1"].number_format == number_format


def test_protection_flags_roundtrip() -> None:
    wb = rp.Workbook()
    ws = wb.active
    ws["A1"] = "locked"
    ws["A2"] = "unlocked"
    ws["A2"].protection = Protection(locked=False, hidden=True)
    ws["A3"] = "unlocked only"
    ws["A3"].protection = Protection(locked=False, hidden=False)
    opx = _opx(wb)
    assert opx["A1"].protection.locked is True
    assert opx["A1"].protection.hidden is False
    assert opx["A2"].protection.locked is False
    assert opx["A2"].protection.hidden is True
    assert opx["A3"].protection.locked is False
    assert opx["A3"].protection.hidden is False


# ---------------------------------------------------------------------------
# Formula and merge fidelity
# ---------------------------------------------------------------------------


def test_formulas_with_shared_formats() -> None:
    wb = rp.Workbook()
    ws = wb.active
    ws["A1"] = 2
    ws["A2"] = 3
    fmt = wb.add_format({"num_format": "0.00", "bold": True})
    ws["A3"] = "=SUM(A1:A2)"
    ws["A3"].font.bold = True
    ws["A3"].number_format = "0.00"
    ws.write_formula(3, 0, "=A3*2", fmt, value=10)
    data = wb.to_bytes()
    opx = openpyxl.load_workbook(io.BytesIO(data), data_only=False).active
    assert opx["A3"].value == "=SUM(A1:A2)"
    assert opx["A4"].value == "=A3*2"
    assert opx["A4"].number_format == "0.00"
    assert opx["A4"].font.bold is True
    cached = openpyxl.load_workbook(io.BytesIO(data), data_only=True).active
    assert cached["A4"].value == 10
    cached_ours = list(rp.load_workbook(data, read_only=True, data_only=True).worksheets[0].values)
    assert cached_ours[3][0] == 10


def test_merged_range_with_format_and_values() -> None:
    wb = rp.Workbook()
    ws = wb.active
    bold = wb.add_format({"bold": True, "bg_color": "#DDEEFF", "align": "center"})
    ws.merge_range(0, 0, 0, 2, "Banner", bold)
    ws.merge_range(1, 0, 2, 0, 42)
    ws["D1"] = "outside"
    opx = _opx(wb)
    assert {str(r) for r in opx.merged_cells.ranges} == {"A1:C1", "A2:A3"}
    assert opx["A1"].value == "Banner"
    assert opx["A1"].font.bold is True
    assert opx["A1"].alignment.horizontal == "center"
    assert opx["A2"].value == 42
    assert opx["D1"].value == "outside"


def test_merged_title_after_value_assignment() -> None:
    wb = rp.Workbook()
    ws = wb.active
    ws["A1"] = "Title"
    ws["A1"].font.bold = True
    ws.merge_cells("A1:C1")
    opx = _opx(wb)
    assert opx["A1"].value == "Title"
    assert opx["A1"].font.bold is True
    assert "A1:C1" in {str(r) for r in opx.merged_cells.ranges}


# ---------------------------------------------------------------------------
# Hyperlinks and images
# ---------------------------------------------------------------------------


def test_hyperlink_default_style_and_target() -> None:
    wb = rp.Workbook()
    ws = wb.active
    ws.write_url(0, 0, "https://example.com/docs", None, "Docs", "Open docs")
    data = wb.to_bytes()
    opx = openpyxl.load_workbook(io.BytesIO(data)).active
    assert opx["A1"].value == "Docs"
    assert opx["A1"].hyperlink.target == "https://example.com/docs"
    assert opx["A1"].hyperlink.tooltip == "Open docs"
    assert opx["A1"].font.underline == "single"
    with rp.load_workbook(data, read_only=True) as ro:
        link = ro.worksheets[0].hyperlinks[0]
        assert (link.ref, link.target, link.tooltip) == ("A1", "https://example.com/docs", "Open docs")


def test_hyperlink_custom_format() -> None:
    wb = rp.Workbook()
    ws = wb.active
    fmt = wb.add_format({"bold": True, "font_color": "blue", "underline": "single"})
    ws.write_url(0, 0, "mailto:test@example.com", fmt, "Email us")
    opx = _opx(wb)
    assert opx["A1"].hyperlink.target == "mailto:test@example.com"
    assert opx["A1"].font.bold is True
    assert opx["A1"].font.color.rgb == "FF0000FF"
    assert opx["A1"].value == "Email us"


def test_hyperlink_literal_string_and_internal_link() -> None:
    wb = rp.Workbook()
    ws = wb.active
    ws.write_url(0, 0, "internal:Sheet!A5", None, "Jump")
    ws.write(1, 0, "plain", None)
    data = wb.to_bytes()
    with rp.load_workbook(data, read_only=True) as ro:
        links = ro.worksheets[0].hyperlinks
        assert links[0].location == "Sheet!A5"
        assert links[0].target is None
        assert ro.worksheets[0]["A2"].value == "plain"
    opx = openpyxl.load_workbook(io.BytesIO(data)).active
    assert opx["A1"].value == "Jump"
    assert opx["A1"].hyperlink.location == "Sheet!A5"


def test_image_insertion_is_stored_in_package(logo_png: Path) -> None:
    wb = rp.Workbook()
    ws = wb.active
    ws.insert_image(0, 0, logo_png)
    data = wb.to_bytes()
    with zipfile.ZipFile(io.BytesIO(data)) as archive:
        media = [name for name in archive.namelist() if name.startswith("xl/media/")]
        assert len(media) == 1
        assert archive.read(media[0]).startswith(b"\x89PNG")
    opx = openpyxl.load_workbook(io.BytesIO(data)).active
    assert len(opx._images) == 1


def test_invalid_image_content_raises(tmp_path: Path) -> None:
    fake = tmp_path / "fake.png"
    fake.write_bytes(b"not really a png")
    wb = rp.Workbook()
    with pytest.raises(ValueError):
        wb.active.insert_image(0, 0, fake)
        wb.to_bytes()


# ---------------------------------------------------------------------------
# Loaded styled fixture roundtrip
# ---------------------------------------------------------------------------


def test_styled_fixture_rewrite_preserves_visual_styles() -> None:
    wb = rp.load_workbook(ASSETS / "styled.xlsx")
    data = wb.to_bytes()
    opx = openpyxl.load_workbook(io.BytesIO(data))
    sheet = opx["Styled"]
    header = sheet["A1"]
    assert header.value == "Header"
    assert header.font.name == "Arial" and header.font.size == 14
    assert header.font.bold and header.font.italic
    assert header.font.underline == "single" and header.font.strike
    assert header.font.color.rgb == "FF112233"
    assert header.fill.patternType == "solid" and header.fill.fgColor.rgb == "FFFFFF00"
    assert header.border.left.style == "thin" and header.border.left.color.rgb == "FFFF0000"
    assert header.border.right.style == "medium"
    assert header.border.top.style == "dashed" and header.border.top.color.rgb == "FF00FF00"
    assert header.border.bottom.style == "double"
    assert header.alignment.horizontal == "center" and header.alignment.vertical == "center"
    assert header.alignment.wrapText is True
    assert header.number_format == "@"
    assert header.protection.locked is False and header.protection.hidden is True
    assert sheet["B2"].number_format == "#,##0.00"
    assert sheet["B2"].font.bold is True and sheet["B2"].font.color.rgb == "FF0055AA"
    assert sheet["B2"].fill.fgColor.rgb == "FFDDEEFF"
    assert sheet["B2"].alignment.horizontal == "right"
    assert sheet["C2"].font.italic and sheet["C2"].font.underline == "double"
    assert sheet["D2"].value == "=B2*2"
    assert sheet["A4"].value == "Merged Title"
    assert sheet["A4"].font.color.rgb == "FFFFFFFF"
    assert sheet["A4"].fill.fgColor.rgb == "FF334E68"
    assert sheet["C6"].number_format == "0.00%"
    assert "A4:C4" in {str(r) for r in sheet.merged_cells.ranges}


def test_styled_fixture_rewrite_preserves_cell_formats_in_our_reader() -> None:
    wb = rp.load_workbook(ASSETS / "styled.xlsx")
    data = wb.to_bytes()
    with rp.load_workbook(data, read_only=True) as ro:
        sheet = ro["Styled"]
        assert sheet["A1"].font.name == "Arial"
        assert sheet["A1"].fill.fgColor.rgb == "FFFFFF00"
        assert sheet["B2"].number_format == "#,##0.00"
        assert sheet["D2"].value == "=B2*2"
        assert sheet["A5"].value == "Example"
        assert sheet.hyperlinks[0].target == "https://example.com"
        assert sheet.sheet_state == "visible"
        assert ro["Hidden"].sheet_state == "hidden"
        assert ro["VeryHidden"].sheet_state == "veryHidden"


def test_cell_property_setters_accept_objects_and_dicts() -> None:
    wb = rp.Workbook()
    ws = wb.active
    ws["A1"] = 1
    ws["A1"].font = {"bold": True, "color": "red"}
    ws["A1"].fill = {"pattern": "solid", "fg_color": "yellow"}
    ws["A1"].border = {"left": {"style": "thin", "color": "blue"}}
    ws["A1"].alignment = {"horizontal": "center"}
    ws["A1"].protection = {"locked": False}
    spec = ws["A1"].style_spec
    assert spec["font"]["bold"] is True
    assert spec["fill"]["fg_color"] == "FFFFFF00"
    assert spec["border"]["left"]["style"] == "thin"
    assert spec["alignment"]["horizontal"] == "center"
    assert spec["protection"]["locked"] is False
    assert ws["A1"].has_style is True


def test_format_snapshot_is_taken_at_write_time() -> None:
    wb = rp.Workbook()
    ws = wb.active
    fmt = wb.add_format({"bold": True})
    ws.write(0, 0, "first", fmt)
    fmt.set_italic().set_font_color("red")
    ws.write(1, 0, "second", fmt)
    data = wb.to_bytes()
    opx = openpyxl.load_workbook(io.BytesIO(data)).active
    assert opx["A1"].font.bold is True
    assert opx["A1"].font.italic is False
    assert opx["A2"].font.bold is True
    assert opx["A2"].font.italic is True
    assert opx["A2"].font.color.rgb == "FFFF0000"
