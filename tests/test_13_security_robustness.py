"""Security-oriented robustness checks for untrusted spreadsheets."""

from __future__ import annotations

import io
import os
import zipfile
from pathlib import Path

import pytest

import ropenpyxl as rp

from conftest import ASSETS


def test_control_characters_roundtrip_without_corrupting_xml() -> None:
    for char in ("\x00", "\x01", "\x0b", "\x1f"):
        wb = rp.Workbook(write_only=True)
        ws = wb.add_worksheet("S")
        ws.write(0, 0, f"a{char}b")
        data = wb.to_bytes()
        with zipfile.ZipFile(io.BytesIO(data)) as archive:
            for name in archive.namelist():
                if name.endswith(".xml"):
                    content = archive.read(name)
                    assert char.encode("utf-8") not in content
        with rp.load_workbook(data, read_only=True) as ro:
            assert ro.worksheets[0]["A1"].value == f"a{char}b"


def test_xml_special_characters_roundtrip() -> None:
    hostile = "<script>alert('x')</script> & \"quotes\" ]]> <!-- comment -->"
    wb = rp.Workbook(write_only=True)
    ws = wb.add_worksheet("<S&>'\"") if False else wb.add_worksheet("S")
    ws.write(0, 0, hostile)
    data = wb.to_bytes()
    with rp.load_workbook(data, read_only=True) as ro:
        assert ro.worksheets[0]["A1"].value == hostile
    import openpyxl

    assert openpyxl.load_workbook(io.BytesIO(data)).active["A1"].value == hostile


def test_formula_injection_is_stored_as_inert_text() -> None:
    dde = "=cmd|' /C calc'!A0"
    wb = rp.Workbook(write_only=True)
    ws = wb.add_worksheet("S")
    ws.write(0, 0, dde)
    ws.write_string(1, 0, dde)  # explicitly literal
    data = wb.to_bytes()
    with rp.load_workbook(data, read_only=True) as ro:
        sheet = ro.worksheets[0]
        assert sheet["A1"].value == dde
        assert sheet["A2"].value == dde
    import openpyxl

    opx = openpyxl.load_workbook(io.BytesIO(data)).active
    assert opx["A1"].value == dde
    assert opx["A2"].value == dde


def test_sheet_titles_cannot_escape_package_paths() -> None:
    wb = rp.Workbook()
    for title in ("../evil", "..\\evil", "xl/worksheets/sheet1", "a/b", "a\\b", "a:b"):
        with pytest.raises(ValueError):
            wb.create_sheet(title)


def test_workbook_package_contains_no_path_traversal_entries() -> None:
    wb = rp.Workbook()
    wb.active["A1"] = "data"
    data = wb.to_bytes()
    with zipfile.ZipFile(io.BytesIO(data)) as archive:
        for name in archive.namelist():
            assert not name.startswith("/")
            assert ".." not in Path(name).parts
            assert "\\" not in name


def test_xml_entity_expansion_attempt_is_rejected_or_inert() -> None:
    buffer = io.BytesIO()
    malicious_workbook = (
        '<?xml version="1.0"?>'
        '<!DOCTYPE workbook [<!ENTITY xxe SYSTEM "file:///etc/passwd">]>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        "<sheets><sheet name=\"&xxe;\" sheetId=\"1\"/></sheets></workbook>"
    )
    with zipfile.ZipFile(buffer, "w") as archive:
        archive.writestr("xl/workbook.xml", malicious_workbook)
        archive.writestr("[Content_Types].xml", "<Types/>")
    try:
        wb = rp.load_workbook(buffer.getvalue(), read_only=True)
    except (ValueError, OSError):
        return
    try:
        # If the parser accepted the document, the entity must not have been
        # expanded into local file contents.
        if wb.sheetnames:
            assert "root:" not in wb.sheetnames[0]
    finally:
        wb.close()


def test_zip_with_path_traversal_entry_is_not_extracted(tmp_path: Path) -> None:
    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, "w") as archive:
        archive.writestr("../../outside.txt", "owned")
        archive.writestr("xl/workbook.xml", "<workbook/>")
    with pytest.raises(ValueError):
        rp.load_workbook(buffer.getvalue(), read_only=True)
    assert not (tmp_path / "outside.txt").exists()


def test_zip_bomb_style_repetition_is_handled_as_invalid_data() -> None:
    # A ZIP containing 8 MB of repeated junk in workbook.xml should fail
    # cleanly with ValueError, not hang or crash the interpreter.
    payload = b"<workbook>" + b"<!-- -->" * 900_000 + b"</workbook>"
    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, "w", compression=zipfile.ZIP_DEFLATED) as archive:
        archive.writestr("xl/workbook.xml", payload)
        archive.writestr("[Content_Types].xml", "<Types/>")
    with pytest.raises(ValueError):
        rp.load_workbook(buffer.getvalue(), read_only=True)


def test_failed_load_releases_file_handle(tmp_path: Path) -> None:
    bad = tmp_path / "corrupt.xlsx"
    bad.write_bytes(b"broken data")
    with pytest.raises(ValueError):
        rp.load_workbook(bad, read_only=True)
    with pytest.raises(ValueError):
        rp.load_workbook(bad)
    os.unlink(bad)
    assert not bad.exists()


def test_null_byte_in_path_is_rejected() -> None:
    with pytest.raises(ValueError):
        rp.load_workbook("bad\x00path.xlsx", read_only=True)


def test_oversized_sheet_name_is_rejected_in_native_writer() -> None:
    from ropenpyxl import _core

    writer = _core.NativeWriter("standard")
    with pytest.raises(ValueError):
        writer.add_sheet("x" * 32)
    # The failed sheet must not remain in the workbook.
    writer.add_sheet("Valid")
    writer.write_cell(0, 0, 0, "ok")
    data = writer.to_bytes()
    with rp.load_workbook(data, read_only=True) as ro:
        assert ro.sheetnames == ["Valid"]


def test_invalid_sheet_name_characters_in_native_writer() -> None:
    from ropenpyxl import _core

    for bad in ("", "a/b", "a:b", "a*b", "a?b", "a[b", "a]b", "a\\b", "'quoted'"):
        writer = _core.NativeWriter("standard")
        with pytest.raises(ValueError):
            writer.add_sheet(bad)
        # Writer remains usable after the rejected sheet.
        writer.add_sheet("Ok")
        writer.write_cell(0, 0, 0, 1)
        data = writer.to_bytes()
        with rp.load_workbook(data, read_only=True) as ro:
            assert ro.sheetnames == ["Ok"]


def test_hyperlinks_with_javascript_scheme_are_not_silently_accepted() -> None:
    # rust_xlsxwriter supports a known set of URL schemes; anything else must
    # raise rather than produce a broken or dangerous relationship.
    wb = rp.Workbook(write_only=True)
    ws = wb.add_worksheet("S")
    with pytest.raises(ValueError):
        ws.write_url(0, 0, "javascript:alert(1)")


def test_formula_with_external_workbook_reference_roundtrips_as_text() -> None:
    formula = "='[Book1.xlsx]Sheet1'!$A$1+1"
    wb = rp.Workbook(write_only=True)
    ws = wb.add_worksheet("S")
    ws.write_formula(0, 0, formula)
    data = wb.to_bytes()
    with rp.load_workbook(data, read_only=True) as ro:
        assert ro.worksheets[0]["A1"].value == formula


def test_very_long_sheet_cell_text_under_limit(tmp_path: Path) -> None:
    text = "A" * 32767
    path = tmp_path / "long.xlsx"
    wb = rp.Workbook(write_only=True)
    ws = wb.add_worksheet("S")
    ws.write(0, 0, text)
    wb.save(path)
    with rp.load_workbook(path, read_only=True) as ro:
        assert ro.worksheets[0]["A1"].value == text


def test_deeply_nested_zip_entries_are_not_traversed() -> None:
    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, "w") as archive:
        archive.writestr("xl/" + "a/" * 50 + "workbook.xml", "<workbook/>")
        archive.writestr("[Content_Types].xml", "<Types/>")
    with pytest.raises(ValueError):
        rp.load_workbook(buffer.getvalue(), read_only=True)


def test_duplicate_zip_entries_do_not_crash() -> None:
    import warnings

    buffer = io.BytesIO()
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        with zipfile.ZipFile(buffer, "w") as archive:
            archive.writestr("xl/workbook.xml", "<workbook/>")
            archive.writestr("xl/workbook.xml", "<workbook/>")
            archive.writestr("[Content_Types].xml", "<Types/>")
    with pytest.raises((ValueError, OSError)):
        rp.load_workbook(buffer.getvalue(), read_only=True)


def test_invalid_utf8_in_path_or_bytes_does_not_crash() -> None:
    with pytest.raises((ValueError, OSError)):
        rp.load_workbook(b"\xff\xfe\x00\x00not-an-xlsx", read_only=True)


def test_reader_cannot_read_outside_declared_sheet_bounds_via_negative_index() -> None:
    from ropenpyxl import _core

    reader = _core.NativeReader(path=str(ASSETS / "basic.xlsx"))
    try:
        with pytest.raises((ValueError, OverflowError)):
            reader.get_cell("Sheet1", -1, 1)
        with pytest.raises((ValueError, OverflowError)):
            reader.get_cell("Sheet1", 1, -1)
        assert reader.get_cell("Sheet1", 10_000, 100, True) is None
    finally:
        reader.close()


def test_extremely_sparse_dense_range_is_refused_safely() -> None:
    # A sheet with cells at A1 and XFD1048576 would require 17 billion dense
    # cells; calamine's MAX_CELLS guard turns this into a clean ValueError.
    wb = rp.Workbook(write_only=True)
    ws = wb.add_worksheet("Sparse")
    ws.write(0, 0, "top-left")
    ws.write(1_048_575, 16_383, "bottom-right")
    data = wb.to_bytes()
    with rp.load_workbook(data, read_only=True) as ro:
        with pytest.raises(ValueError, match="Cell limit exceeded"):
            ro["Sparse"].cell(1, 1).value
