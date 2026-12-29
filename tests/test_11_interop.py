"""Interoperability tests against openpyxl, XlsxWriter and calamine formats."""

from __future__ import annotations

import datetime as dt
import io
import math
from pathlib import Path

import openpyxl
import pytest
import xlsxwriter

import ropenpyxl as rp

from conftest import ASSETS


def _assert_values_equal(ours, theirs, context: str) -> None:
    if isinstance(ours, float) or isinstance(theirs, float):
        if ours is None or theirs is None:
            assert ours is theirs, context
            return
        assert math.isclose(float(ours), float(theirs), rel_tol=1e-9, abs_tol=1e-9), context
        return
    if isinstance(theirs, dt.datetime) and isinstance(ours, dt.datetime):
        assert ours.replace(microsecond=0) == theirs.replace(microsecond=0), context
        return
    assert ours == theirs, context


@pytest.mark.parametrize(
    ("filename", "sheet"),
    [
        ("basic.xlsx", "Sheet1"),
        ("basic.xlsx", "Hidden"),
        ("styled.xlsx", "Styled"),
        ("formulas_cached.xlsx", "Calc"),
    ],
)
def test_reader_matches_openpyxl_cell_for_cell(filename: str, sheet: str) -> None:
    path = ASSETS / filename
    opx = openpyxl.load_workbook(path, data_only=True)[sheet]
    with rp.load_workbook(path, read_only=True, data_only=True) as ours_wb:
        ours = ours_wb[sheet]
        for row in range(1, ours.max_row + 1):
            for col in range(1, ours.max_column + 1):
                expected = opx.cell(row=row, column=col).value
                actual = ours.cell(row, col).value
                _assert_values_equal(actual, expected, f"{filename}:{sheet}!R{row}C{col}")


@pytest.mark.parametrize(("filename", "sheet"), [("basic.xlsx", "Sheet1"), ("formulas_cached.xlsx", "Calc")])
def test_formula_text_matches_openpyxl(filename: str, sheet: str) -> None:
    path = ASSETS / filename
    opx = openpyxl.load_workbook(path, data_only=False)[sheet]
    with rp.load_workbook(path, read_only=True, data_only=False) as ours_wb:
        ours = ours_wb[sheet]
        for row in range(1, ours.max_row + 1):
            for col in range(1, ours.max_column + 1):
                expected = opx.cell(row=row, column=col).value
                actual = ours.cell(row, col).value
                _assert_values_equal(actual, expected, f"{filename}:{sheet}!R{row}C{col}")


def test_shared_and_inline_strings_both_readable() -> None:
    # openpyxl writes shared strings (legacy path); our write-only mode writes inline strings.
    path = ASSETS / "basic.xlsx"
    with rp.load_workbook(path, read_only=True) as wb:
        shared_value = wb["Sheet1"]["B2"].value

    wb2 = rp.Workbook(write_only=True)
    ws2 = wb2.add_worksheet("Sheet1")
    ws2.write(1, 1, shared_value)
    inline_bytes = wb2.to_bytes()
    with rp.load_workbook(inline_bytes, read_only=True) as wb3:
        assert wb3["Sheet1"]["B2"].value == shared_value
    opx = openpyxl.load_workbook(io.BytesIO(inline_bytes))
    assert opx["Sheet1"]["B2"].value == shared_value


def test_openpyxl_can_read_our_written_workbook_with_rich_features(tmp_path: Path, logo_png: Path) -> None:
    target = tmp_path / "ours.xlsx"
    wb = rp.Workbook(memory_mode="standard")
    ws = wb.active
    ws.title = "Features"
    ws.append(["Name", "Value", "When"])
    ws["A1"].font.bold = True
    ws["A2"] = "Alice"
    ws["B2"] = 12.5
    ws["B2"].number_format = "0.00"
    ws["C2"] = dt.datetime(2024, 2, 3, 4, 5, 6)
    ws.merge_cells("A4:C4")
    ws["A4"] = "Merged"
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = "A1:C2"
    ws.write_url(4, 0, "https://example.com", None, "Example")
    ws.insert_image(5, 0, logo_png)
    wb.properties.title = "Interop"
    wb.save(target)

    opx = openpyxl.load_workbook(target)
    sheet = opx["Features"]
    assert sheet["A1"].value == "Name"
    assert sheet["A1"].font.bold is True
    assert sheet["B2"].value == 12.5
    assert sheet["B2"].number_format == "0.00"
    assert sheet["C2"].value == dt.datetime(2024, 2, 3, 4, 5, 6)
    assert sheet["A4"].value == "Merged"
    assert "A4:C4" in {str(r) for r in sheet.merged_cells.ranges}
    assert sheet.freeze_panes == "A2"
    assert sheet.auto_filter.ref == "A1:C2"
    assert sheet["A5"].hyperlink.target == "https://example.com"
    assert len(sheet._images) == 1
    assert opx.properties.title == "Interop"


def test_openpyxl_resave_remains_readable_by_us(tmp_path: Path) -> None:
    # ours -> openpyxl -> ours
    wb = rp.Workbook()
    ws = wb.active
    ws["A1"] = "roundtrip"
    ws["A2"] = 123.45
    ws["A2"].number_format = "#,##0.00"
    ws["A3"] = dt.date(2024, 5, 6)
    ws["A3"].font.bold = True
    ws.merge_cells("B1:C1")
    ws["B1"] = "merged"
    first = tmp_path / "first.xlsx"
    wb.save(first)

    opx = openpyxl.load_workbook(first)
    opx.active["D4"] = "added by openpyxl"
    second = tmp_path / "second.xlsx"
    opx.save(second)

    with rp.load_workbook(second, read_only=True) as back:
        sheet = back.active
        assert sheet["A1"].value == "roundtrip"
        assert sheet["A2"].value == 123.45
        assert sheet["A2"].number_format == "#,##0.00"
        assert sheet["A3"].value == dt.datetime(2024, 5, 6, 0, 0)
        assert sheet["A3"].font.bold is True
        assert sheet["B1"].value == "merged"
        assert "B1:C1" in sheet.merged_cells
        assert sheet["D4"].value == "added by openpyxl"


def test_reads_xlsxwriter_workbooks_with_cached_formulas() -> None:
    with rp.load_workbook(ASSETS / "formulas_cached.xlsx", read_only=True, data_only=True) as wb:
        sheet = wb["Calc"]
        assert sheet["C2"].value == 30
        assert sheet["C3"].value == 60
        assert sheet["C4"].value == "big"
        assert sheet["C5"].value == 90
        assert sheet["A4"].value == dt.datetime(2024, 1, 2, 3, 4, 5)
    with rp.load_workbook(ASSETS / "types.xlsx", read_only=True) as wb:
        sheet = wb["Types"]
        assert sheet["B11"].value == "Tiếng Việt 日本語 😀"
        assert sheet["B12"].value == "<tag> & \"quoted\" 'single'"
        assert sheet["B13"].value == dt.datetime(2024, 12, 31, 0, 0)
        assert sheet["B15"].value == dt.time(23, 59, 58)
        assert sheet["B16"].value == dt.timedelta(days=1, seconds=43200)


def test_xlsxwriter_and_our_reader_agree_on_large_fixture() -> None:
    with rp.load_workbook(ASSETS / "large_5000.xlsx", read_only=True) as wb:
        sheet = wb["Sales"]
        assert sheet.max_row == 5001
        assert sheet.max_column == 8
        header = next(sheet.iter_rows(min_row=1, max_row=1, values_only=True))
        assert header == ("id", "date", "region", "product", "units", "price", "revenue", "status")
        first = next(sheet.iter_rows(min_row=2, max_row=2, values_only=True))
        assert first[0] == 1
        assert first[2] == "South"
        assert isinstance(first[1], dt.datetime)
        last = next(sheet.iter_rows(min_row=5001, max_row=5001, values_only=True))
        assert last[0] == 5000


def test_calamine_ods_path_interoperates() -> None:
    with rp.load_workbook(ASSETS / "minimal.ods", read_only=True) as wb:
        rows = list(wb["Sheet1"].values)
        assert rows == [("name", "value"), ("alpha", 12.5), ("beta", 7.0)]
    # Copying the ODS through our engine produces a standard xlsx readable by openpyxl.
    data = rp.copy_workbook(ASSETS / "minimal.ods")
    opx = openpyxl.load_workbook(io.BytesIO(data)).active
    assert opx["A1"].value == "name"
    assert opx["B2"].value == 12.5
    assert opx["A3"].value == "beta"


def test_unicode_sheet_names_and_cells_survive_all_engines(tmp_path: Path) -> None:
    title = "Báo_Cáo_2025"
    wb = rp.Workbook(memory_mode="standard")
    ws = wb.active
    ws.title = title
    ws["A1"] = "Doanh thu"
    ws["B1"] = "₫1.250.000"
    ws["C1"] = "日本語"
    target = tmp_path / "unicode.xlsx"
    wb.save(target)
    opx = openpyxl.load_workbook(target)
    assert opx.sheetnames == [title]
    assert opx[title]["A1"].value == "Doanh thu"
    with rp.load_workbook(target, read_only=True) as ro:
        assert ro.sheetnames == [title]
        assert ro[title]["C1"].value == "日本語"


def test_xlsxwriter_authored_file_can_be_edited_and_read_by_openpyxl(tmp_path: Path) -> None:
    source = tmp_path / "authored.xlsx"
    authored = xlsxwriter.Workbook(str(source))
    sheet = authored.add_worksheet("Data")
    bold = authored.add_format({"bold": True, "bg_color": "#FFFF00"})
    sheet.write_row("A1", ["Name", "Value"], bold)
    sheet.write("A2", "Alice")
    sheet.write_number("B2", 10)
    sheet.write_formula("B3", "=SUM(B2:B2)", None, 10)
    authored.close()

    wb = rp.load_workbook(source)
    wb["Data"]["B2"] = 25
    target = tmp_path / "edited.xlsx"
    wb.save(target)
    opx = openpyxl.load_workbook(target)["Data"]
    assert opx["A1"].value == "Name"
    assert opx["A1"].font.bold is True
    assert opx["A1"].fill.fgColor.rgb == "FFFFFF00"
    assert opx["B2"].value == 25
    assert opx["B3"].value == "=SUM(B2:B2)"


def test_copy_workbook_is_readable_by_openpyxl(tmp_path: Path) -> None:
    target = tmp_path / "copied.xlsx"
    rp.copy_workbook(ASSETS / "styled.xlsx", target)
    opx = openpyxl.load_workbook(target)
    assert opx.sheetnames == ["Styled", "Second", "Hidden", "VeryHidden"]
    assert opx["Styled"]["D2"].value == "=B2*2"
    assert opx["Styled"]["A1"].font.name == "Arial"
    assert opx["Styled"]["A1"].fill.fgColor.rgb == "FFFFFF00"


def test_binary_roundtrip_through_bytes_and_filelike() -> None:
    source_bytes = (ASSETS / "styled.xlsx").read_bytes()
    wb = rp.load_workbook(io.BytesIO(source_bytes))
    output = io.BytesIO()
    wb.save(output)
    data = output.getvalue()
    assert data[:2] == b"PK"
    opx = openpyxl.load_workbook(io.BytesIO(data))
    assert opx["Styled"]["A1"].value == "Header"
    assert opx["Styled"]["B2"].fill.fgColor.rgb == "FFDDEEFF"


def test_date_time_roundtrip_across_engines(tmp_path: Path) -> None:
    source = tmp_path / "dates.xlsx"
    created = openpyxl.Workbook()
    sheet = created.active
    sheet["A1"] = dt.datetime(2024, 12, 31, 23, 59, 58)
    sheet["A2"] = dt.date(2025, 1, 2)
    with_format = dt.datetime(2025, 2, 3, 4, 5, 6)
    sheet["A3"] = with_format
    sheet["A3"].number_format = "yyyy-mm-dd hh:mm:ss"
    created.save(source)

    wb = rp.load_workbook(source)
    assert wb.active["A1"].value == dt.datetime(2024, 12, 31, 23, 59, 58)
    assert wb.active["A2"].value == dt.datetime(2025, 1, 2, 0, 0)
    wb.active["A4"] = dt.date(2025, 3, 4)
    wb.active["A5"] = dt.timedelta(hours=2, minutes=15)
    target = tmp_path / "dates_copy.xlsx"
    wb.save(target)

    opx = openpyxl.load_workbook(target).active
    assert opx["A1"].value == dt.datetime(2024, 12, 31, 23, 59, 58)
    assert opx["A4"].value == dt.datetime(2025, 3, 4, 0, 0)
    assert opx["A5"].value == dt.timedelta(hours=2, minutes=15)
    with rp.load_workbook(target, read_only=True) as back:
        assert back.active["A5"].value == dt.timedelta(hours=2, minutes=15)
        assert back.active["A4"].value == dt.datetime(2025, 3, 4, 0, 0)


def test_properties_written_by_us_visible_in_openpyxl_and_reader(tmp_path: Path) -> None:
    wb = rp.Workbook(write_only=True)
    ws = wb.add_worksheet("S")
    ws.append(["x"])
    wb.properties.title = "Title"
    wb.properties.subject = "Subject"
    wb.properties.creator = "Creator"
    wb.properties.description = "Description"
    wb.properties.keywords = "one,two"
    wb.properties.category = "Category"
    path = tmp_path / "props.xlsx"
    wb.save(path)
    opx = openpyxl.load_workbook(path)
    assert opx.properties.title == "Title"
    assert opx.properties.subject == "Subject"
    assert opx.properties.creator == "Creator"
    assert opx.properties.description == "Description"
    assert opx.properties.keywords == "one,two"
    assert opx.properties.category == "Category"
    with rp.load_workbook(path, read_only=True) as ro:
        assert ro.properties.title == "Title"
        assert ro.properties.description == "Description"


def test_reading_dates_from_openpyxl_with_time_only_cells(tmp_path: Path) -> None:
    path = tmp_path / "time.xlsx"
    wb = openpyxl.Workbook()
    sheet = wb.active
    sheet["A1"] = dt.time(13, 45, 30)
    sheet["A2"] = dt.time(0, 0, 0)
    sheet["A2"].number_format = "hh:mm:ss"
    wb.save(path)
    with rp.load_workbook(path, read_only=True) as ro:
        value = ro.active["A1"].value
        # openpyxl stores time-only cells as fractions with a time number format.
        assert isinstance(value, dt.time)
        assert value == dt.time(13, 45, 30)


def test_interop_boolean_and_error_values() -> None:
    with rp.load_workbook(ASSETS / "types.xlsx", read_only=True) as wb:
        sheet = wb["Types"]
        assert sheet["B7"].value is True
        assert sheet["B8"].value is False
    with rp.load_workbook(ASSETS / "types.xlsx", read_only=True, data_only=True) as wb:
        value = wb["Types"]["B18"].value
        assert value is None or value == "#DIV/0!"
