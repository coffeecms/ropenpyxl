"""Error handling, boundary conditions and defensive tests."""

from __future__ import annotations

import datetime as dt
import io
import math
import zipfile
from pathlib import Path

import openpyxl
import pytest

import ropenpyxl as rp
from ropenpyxl import _core

from conftest import ASSETS


# ---------------------------------------------------------------------------
# Mixed invalid workbook structures
# ---------------------------------------------------------------------------


def test_save_without_sheets_and_with_all_hidden() -> None:
    wb = rp.Workbook()
    wb.remove(wb.active)
    with pytest.raises(ValueError, match="at least one worksheet"):
        wb.to_bytes()

    wb2 = rp.Workbook()
    wb2.active.sheet_state = "hidden"
    with pytest.raises(ValueError, match="visible"):
        wb2.to_bytes()


def test_normal_workbook_memory_modes_are_validated() -> None:
    with pytest.raises(ValueError, match="memory_mode"):
        rp.Workbook(memory_mode="fast")


def test_normal_workbook_can_save_with_low_memory_mode() -> None:
    wb = rp.Workbook(memory_mode="low_memory")
    ws = wb.active
    ws["A1"] = "h1"
    ws["B1"] = "h2"
    ws["A2"] = 1
    ws["B2"] = "=A2*2"
    data = wb.to_bytes()
    with rp.load_workbook(data, read_only=True) as ro:
        assert list(ro.worksheets[0].values) == [("h1", "h2"), (1, "=A2*2")]


def test_normal_workbook_constant_memory_mode() -> None:
    wb = rp.Workbook(memory_mode="constant_memory")
    ws = wb.active
    ws["A1"] = 10
    ws["A2"] = 20
    data = wb.to_bytes()
    rows = list(rp.load_workbook(data, read_only=True).worksheets[0].values)
    assert rows == [(10,), (20,)]


# ---------------------------------------------------------------------------
# Invalid cell values and formulas
# ---------------------------------------------------------------------------


def test_nan_and_infinity_rejected_on_save() -> None:
    for value in (float("nan"), float("inf"), float("-inf")):
        wb = rp.Workbook()
        wb.active["A1"] = value
        with pytest.raises(ValueError, match="NaN and infinity"):
            wb.to_bytes()


def test_nan_and_infinity_rejected_immediately_in_write_only() -> None:
    for value in (float("nan"), float("inf"), float("-inf")):
        wb = rp.Workbook(write_only=True)
        ws = wb.add_worksheet("S")
        with pytest.raises(ValueError, match="NaN and infinity"):
            ws.write(0, 0, value)


def test_string_length_limit_enforced() -> None:
    max_len = 32767
    wb = rp.Workbook()
    ws = wb.active
    ws["A1"] = "x" * max_len
    data = wb.to_bytes()
    with rp.load_workbook(data, read_only=True) as ro:
        assert len(ro.worksheets[0]["A1"].value) == max_len

    wb2 = rp.Workbook()
    wb2.active["A1"] = "x" * (max_len + 1)
    with pytest.raises(ValueError):
        wb2.to_bytes()

    wb3 = rp.Workbook(write_only=True)
    ws3 = wb3.add_worksheet("S")
    with pytest.raises(ValueError):
        ws3.write(0, 0, "x" * (max_len + 1))


def test_unsupported_cell_value_type() -> None:
    wb = rp.Workbook()
    wb.active["A1"] = object()
    with pytest.raises(TypeError, match="unsupported cell value type"):
        wb.to_bytes()

    wb2 = rp.Workbook(write_only=True)
    ws2 = wb2.add_worksheet("S")
    with pytest.raises(TypeError, match="unsupported cell value type"):
        ws2.write(0, 0, object())


def test_values_convertible_to_float_are_accepted() -> None:
    class Money:
        def __float__(self) -> float:
            return 12.75

    wb = rp.Workbook()
    wb.active["A1"] = Money()
    data = wb.to_bytes()
    rows = list(rp.load_workbook(data, read_only=True).worksheets[0].values)
    assert rows == [(12.75,)]


def test_huge_python_integer_is_written_as_double() -> None:
    wb = rp.Workbook()
    wb.active["A1"] = 2**70
    value = list(rp.load_workbook(wb.to_bytes(), read_only=True).worksheets[0].values)[0][0]
    assert value == float(2**70)


def test_float_overflow_from_huge_integer() -> None:
    wb = rp.Workbook(write_only=True)
    ws = wb.add_worksheet("S")
    with pytest.raises((OverflowError, ValueError)):
        ws.write(0, 0, 10**400)


def test_empty_formulas_rejected_everywhere() -> None:
    wb = rp.Workbook()
    ws = wb.active
    with pytest.raises(ValueError):
        ws["A1"] = "="
    with pytest.raises(ValueError):
        ws["A1"] = "=   "
    with pytest.raises(ValueError):
        ws.write_formula(0, 0, "=")
    with pytest.raises(ValueError):
        ws.write_formula(0, 0, "")

    wb2 = rp.Workbook(write_only=True)
    ws2 = wb2.add_worksheet("S")
    with pytest.raises(ValueError):
        ws2.write_formula(0, 0, "=")
    with pytest.raises(ValueError):
        ws2.write(0, 0, "=")


def test_literal_equals_sign_via_write_string_is_allowed() -> None:
    wb = rp.Workbook(write_only=True)
    ws = wb.add_worksheet("S")
    ws.write_string(0, 0, "=")
    ws.write_string(0, 1, "=SUM(A1:A1)")
    data = wb.to_bytes()
    assert list(rp.load_workbook(data, read_only=True).worksheets[0].values) == [
        ("=", "=SUM(A1:A1)")
    ]


def test_formula_text_is_stored_verbatim_without_locale_rewriting() -> None:
    wb = rp.Workbook(write_only=True)
    ws = wb.add_worksheet("S")
    ws.write_formula(0, 0, "=SUM(A2:A3)")
    ws.write_formula(1, 0, '=IF(A2>5,"big","small")')
    data = wb.to_bytes()
    rows = list(rp.load_workbook(data, read_only=True).worksheets[0].values)
    assert rows == [("=SUM(A2:A3)",), ('=IF(A2>5,"big","small")',)]
    opx = openpyxl.load_workbook(io.BytesIO(data)).active
    assert opx["A2"].value == '=IF(A2>5,"big","small")'


def test_write_datetime_rejects_out_of_range_years() -> None:
    wb = rp.Workbook(write_only=True)
    ws = wb.add_worksheet("S")
    with pytest.raises(ValueError, match="1900 and 9999"):
        ws.write(0, 0, dt.datetime(1899, 12, 31))
    with pytest.raises(ValueError, match="1900 and 9999"):
        ws.write(0, 0, dt.date(1, 1, 1))


# ---------------------------------------------------------------------------
# Invalid coordinates and worksheet operations
# ---------------------------------------------------------------------------


@pytest.mark.parametrize(
    ("row", "col", "value"),
    [(-1, 0, 1), (0, -1, 1), (1_048_576, 0, 1), (0, 16_384, 1), (-5, -5, 1)],
)
def test_normal_worksheet_write_coordinates_validated(row: int, col: int, value) -> None:
    wb = rp.Workbook()
    with pytest.raises(ValueError):
        wb.active.write(row, col, value)
    with pytest.raises(ValueError):
        wb.active.write_row(row, col, [1, 2])
    with pytest.raises(ValueError):
        wb.active.write_column(row, col, [1, 2])


@pytest.mark.parametrize(
    ("row", "col"),
    [(-1, 0), (0, -1), (1_048_576, 0), (0, 16_384)],
)
def test_write_only_coordinates_validated(row: int, col: int) -> None:
    wb = rp.Workbook(write_only=True)
    ws = wb.add_worksheet("S")
    with pytest.raises(ValueError):
        ws.write(row, col, 1)
    with pytest.raises(ValueError):
        ws.write_row(row, col, [1])
    with pytest.raises(ValueError):
        ws.write_column(row, col, [1])
    with pytest.raises(ValueError):
        ws.write_string(row, col, "x")
    with pytest.raises(ValueError):
        ws.write_formula(row, col, "=1")
    with pytest.raises(ValueError):
        ws.write_url(row, col, "https://example.com")


def test_last_valid_cell_coordinates_work() -> None:
    wb = rp.Workbook(write_only=True)
    ws = wb.add_worksheet("S")
    row = 1_048_575
    col = 16_383
    ws["A1"] = 1
    ws.write(row, col, "corner")
    assert ws.max_row == 1_048_576 and ws.max_column == 16_384
    data = wb.to_bytes()
    # The write path supports Excel's full grid.  Verify the corner cell in
    # the OOXML package itself.
    with zipfile.ZipFile(io.BytesIO(data)) as archive:
        sheet_xml = archive.read("xl/worksheets/sheet1.xml").decode("utf-8")
        assert 'r="XFD1048576"' in sheet_xml
        assert 'r="A1"' in sheet_xml
    # Reading a sheet whose dense bounding box would be 17 billion cells is
    # refused by calamine's 100M-cell safety limit instead of exhausting RAM.
    reader = _core.NativeReader(data=data)
    try:
        with pytest.raises(ValueError, match="Cell limit exceeded"):
            reader.get_cell("S", row + 1, col + 1)
    finally:
        reader.close()


def test_row_and_column_overflow_in_write_row() -> None:
    wb = rp.Workbook(write_only=True)
    ws = wb.add_worksheet("S")
    with pytest.raises(ValueError):
        ws.write_row(0, 16_383, [1, 2])


def test_invalid_merge_ranges_and_overlap() -> None:
    wb = rp.Workbook()
    ws = wb.active
    ws.merge_cells("A1:B2")
    with pytest.raises(ValueError, match="overlaps"):
        ws.merge_cells("B2:C3")
    with pytest.raises(ValueError):
        ws.merge_cells("A1:A1")
    with pytest.raises(ValueError):
        ws.merge_range(2, 2, 1, 1, "bad")
    with pytest.raises(ValueError):
        ws.merge_range(0, 0, 0, 0, "bad")


def test_merge_single_cell_native_validation() -> None:
    wb = rp.Workbook(write_only=True)
    ws = wb.add_worksheet("S")
    with pytest.raises(ValueError):
        ws.merge_range(1, 1, 1, 1, "single")
    with pytest.raises(ValueError):
        ws.merge_cells("B2:B2")


def test_remove_missing_merge_raises() -> None:
    wb = rp.Workbook()
    with pytest.raises(KeyError):
        wb.active.unmerge_cells("A1:B2")


# ---------------------------------------------------------------------------
# Style / property validation
# ---------------------------------------------------------------------------


def test_invalid_tab_color_and_auto_filter_and_zoom() -> None:
    wb = rp.Workbook()
    ws = wb.active
    with pytest.raises(ValueError):
        ws.set_tab_color("not-a-color")
    with pytest.raises(ValueError):
        ws.auto_filter.ref = "A1:"
    with pytest.raises(ValueError):
        ws.set_zoom(9)
    with pytest.raises(ValueError):
        ws.set_zoom(401)


def test_invalid_write_only_tab_color_and_zoom() -> None:
    wb = rp.Workbook(write_only=True)
    ws = wb.add_worksheet("S")
    with pytest.raises(ValueError):
        ws.set_tab_color("bogus")
    with pytest.raises(ValueError):
        ws.set_zoom(1)


def test_invalid_style_objects_raise_before_save() -> None:
    wb = rp.Workbook()
    ws = wb.active
    with pytest.raises(ValueError):
        ws["A1"].fill = rp.PatternFill("not-a-pattern")
    with pytest.raises(ValueError):
        ws["A1"].border = rp.Border(left=rp.Side("not-a-border"))
    with pytest.raises(ValueError):
        ws["A1"].alignment = rp.Alignment(horizontal="diagonal")
    with pytest.raises(ValueError):
        rp.Format({"font_color": "not-a-color"})


def test_native_invalid_format_id_and_sheet_index() -> None:
    writer = _core.NativeWriter("standard")
    assert writer.add_sheet("S") == 0
    with pytest.raises(ValueError, match="unknown format id"):
        writer.write_cell(0, 0, 0, "x", 999)
    with pytest.raises(ValueError):
        writer.write_cell(5, 0, 0, "x")
    # Duplicate names are accepted when adding but rejected at save time.
    assert writer.add_sheet("S") == 1
    with pytest.raises(ValueError, match="already been used"):
        writer.to_bytes()


def test_native_writer_closed_after_save_and_on_error() -> None:
    writer = _core.NativeWriter("standard")
    writer.add_sheet("S")
    data = writer.to_bytes()
    assert data[:2] == b"PK"
    assert writer.is_closed() is True
    with pytest.raises(RuntimeError):
        writer.to_bytes()
    with pytest.raises(RuntimeError):
        writer.add_sheet("T")


def test_native_writer_invalid_constructor_arguments() -> None:
    with pytest.raises(ValueError):
        _core.NativeWriter("unknown-mode")


def test_native_zip_compression_and_read_only_flags() -> None:
    writer = _core.NativeWriter("standard")
    writer.add_sheet("S")
    writer.write_cell(0, 0, 0, "x")
    with pytest.raises(ValueError):
        writer.set_zip_compression_level(10)
    writer.set_zip_compression_level(1)
    writer.set_read_only_recommended()
    data = writer.to_bytes()
    with zipfile.ZipFile(io.BytesIO(data)) as archive:
        workbook = archive.read("xl/workbook.xml").decode()
        assert "readOnlyRecommended" in workbook


# ---------------------------------------------------------------------------
# Invalid image / hyperlink / file handling
# ---------------------------------------------------------------------------


def test_insert_image_validation(tmp_path: Path, logo_png: Path) -> None:
    wb = rp.Workbook()
    ws = wb.active
    with pytest.raises(FileNotFoundError):
        ws.insert_image(0, 0, tmp_path / "missing.png")
    with pytest.raises(ValueError):
        ws.insert_image(0, 0, logo_png, {"x_scale": 0})
    with pytest.raises(ValueError):
        ws.insert_image(0, 0, logo_png, {"y_scale": -1})
    with pytest.raises(ValueError):
        ws.insert_image(0, 0, logo_png, {"x_offset": -1})
    with pytest.raises(ValueError):
        ws.insert_image(-1, 0, logo_png)
    with pytest.raises(TypeError):
        ws.insert_image(0, 0, 123)


def test_write_only_image_validation(tmp_path: Path, logo_png: Path) -> None:
    wb = rp.Workbook(write_only=True)
    ws = wb.add_worksheet("S")
    with pytest.raises(FileNotFoundError):
        ws.insert_image(0, 0, tmp_path / "missing.png")
    with pytest.raises(ValueError):
        ws.insert_image(0, 0, logo_png, {"x_scale": 0})
    with pytest.raises(ValueError):
        ws.insert_image(0, 0, logo_png, {"x_scale": float("nan")})


def test_write_url_validation() -> None:
    wb = rp.Workbook()
    ws = wb.active
    with pytest.raises(ValueError):
        ws.write_url(0, 0, "")
    with pytest.raises(ValueError):
        ws.write_url(0, 0, 123)  # type: ignore[arg-type]


def test_save_to_unwritable_path_raises_oserror(tmp_path: Path) -> None:
    wb = rp.Workbook()
    wb.active["A1"] = "x"
    target = tmp_path / "missing_dir" / "file.xlsx"
    with pytest.raises(OSError):
        wb.save(target)
    # The editable workbook stays reusable after a failed save.
    good = tmp_path / "good.xlsx"
    wb.save(good)
    assert good.exists()


def test_save_to_directory_path_raises_oserror(tmp_path: Path) -> None:
    wb = rp.Workbook()
    wb.active["A1"] = "x"
    with pytest.raises(OSError):
        wb.save(tmp_path)


def test_loaded_workbook_with_unknown_data_only_type_errors() -> None:
    with pytest.raises((TypeError, ValueError)):
        rp.load_workbook(ASSETS / "basic.xlsx", read_only=True, data_only="yes")


# ---------------------------------------------------------------------------
# Corrupt and adversarial containers
# ---------------------------------------------------------------------------


def test_truncated_xlsx_raises_value_error(tmp_path: Path) -> None:
    data = (ASSETS / "basic.xlsx").read_bytes()
    truncated = tmp_path / "truncated.xlsx"
    truncated.write_bytes(data[: len(data) // 3])
    with pytest.raises(ValueError):
        rp.load_workbook(truncated, read_only=True)
    with pytest.raises(ValueError):
        rp.load_workbook(data[: len(data) // 3], read_only=True)


def test_plain_zip_is_not_accepted_as_workbook(tmp_path: Path) -> None:
    archive_path = tmp_path / "fake.xlsx"
    with zipfile.ZipFile(archive_path, "w") as archive:
        archive.writestr("hello.txt", "world")
    data = archive_path.read_bytes()
    with pytest.raises(ValueError):
        rp.load_workbook(data, read_only=True)


def test_zip_with_empty_workbook_xml_is_rejected() -> None:
    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, "w") as archive:
        archive.writestr("xl/workbook.xml", "<workbook/>")
        archive.writestr("[Content_Types].xml", "<Types/>")
    with pytest.raises(ValueError):
        rp.load_workbook(buffer.getvalue(), read_only=True)


def test_random_bytes_never_crash() -> None:
    import random

    rng = random.Random(1234)
    for _ in range(25):
        blob = bytes(rng.getrandbits(8) for _ in range(rng.randint(1, 512)))
        with pytest.raises((ValueError, OSError)):
            rp.load_workbook(blob, read_only=True)


def test_path_that_is_directory_raises_oserror(tmp_path: Path) -> None:
    with pytest.raises((OSError, ValueError)):
        rp.load_workbook(tmp_path)


def test_zip_path_traversal_names_are_not_extracted(tmp_path: Path) -> None:
    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, "w") as archive:
        archive.writestr("../../evil.txt", "payload")
        archive.writestr("xl/workbook.xml", "<workbook/>")
    payload = buffer.getvalue()
    with pytest.raises(ValueError):
        rp.load_workbook(payload, read_only=True)
    assert not (tmp_path / "evil.txt").exists()


# ---------------------------------------------------------------------------
# Cross-checks with foreign invalid inputs
# ---------------------------------------------------------------------------


def test_unsupported_keyword_memory_mode_for_loaded_workbook() -> None:
    with pytest.raises(ValueError):
        rp.load_workbook(ASSETS / "basic.xlsx", memory_mode="constant_memory")


def test_read_only_workbook_has_no_write_methods() -> None:
    with rp.load_workbook(ASSETS / "basic.xlsx", read_only=True) as wb:
        sheet = wb["Sheet1"]
        assert not hasattr(sheet, "append")
        with pytest.raises(AttributeError):
            sheet.title = "New"  # type: ignore[misc]
        with pytest.raises(AttributeError):
            sheet["A1"].value = "x"  # type: ignore[misc]


def test_editable_sheet_cell_setters_validate_coordinate_types() -> None:
    wb = rp.Workbook()
    ws = wb.active
    with pytest.raises(ValueError):
        ws["A0"] = 1
    with pytest.raises(ValueError):
        ws["A1"] = "="
    with pytest.raises(TypeError):
        ws.cell(None, 1)  # type: ignore[arg-type]


def test_worksheet_state_and_auto_filter_empty_values() -> None:
    wb = rp.Workbook()
    ws = wb.active
    ws.sheet_state = "veryHidden"
    assert ws.sheet_state == "veryHidden"
    ws.sheet_state = "visible"
    ws.auto_filter.ref = None
    assert ws.auto_filter.ref is None


def test_workbook_title_rename_errors(asset_copy) -> None:
    wb = rp.load_workbook(asset_copy("basic.xlsx"))
    with pytest.raises(ValueError, match="already in use"):
        wb["Sheet1"].title = "hidden"
    with pytest.raises(ValueError):
        wb["Sheet1"].title = ""
    with pytest.raises(ValueError):
        wb["Sheet1"].title = "x" * 32
    with pytest.raises(ValueError):
        wb["Sheet1"].title = "bad[name]"
    assert wb["Sheet1"].title == "Sheet1"
