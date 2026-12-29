"""Tests for the ``ropenpyxl`` command line interface."""

from __future__ import annotations

import csv
import json
import subprocess
import sys
from pathlib import Path

import pytest

import ropenpyxl as rp

from conftest import ASSETS


def run_cli(*args: str) -> subprocess.CompletedProcess[str]:
    return subprocess.run(
        [sys.executable, "-m", "ropenpyxl", *args],
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        timeout=120,
    )


def test_cli_version() -> None:
    result = run_cli("--version")
    assert result.returncode == 0
    assert "ropenpyxl 1.0.0" in result.stdout


def test_cli_help() -> None:
    result = run_cli("--help")
    assert result.returncode == 0
    for command in ("info", "convert", "export-csv", "import-csv"):
        assert command in result.stdout


def test_cli_info_text() -> None:
    result = run_cli("info", str(ASSETS / "basic.xlsx"))
    assert result.returncode == 0, result.stderr
    assert "Sheets: 3" in result.stdout
    assert "Sheet1 [visible]" in result.stdout
    assert "Hidden [hidden]" in result.stdout
    assert "A1:F9" in result.stdout
    assert "Basic Fixture" in result.stdout
    assert "Scores" in result.stdout
    assert "VBA project: no" in result.stdout


def test_cli_info_json() -> None:
    result = run_cli("info", str(ASSETS / "styled.xlsx"), "--json")
    assert result.returncode == 0, result.stderr
    payload = json.loads(result.stdout)
    assert payload["file"].endswith("styled.xlsx")
    assert [sheet["name"] for sheet in payload["sheets"]] == ["Styled", "Second", "Hidden", "VeryHidden"]
    styled = payload["sheets"][0]
    assert styled["max_row"] == 6 and styled["max_column"] == 4
    assert styled["merged_ranges"] == ["A4:C4"]
    assert styled["hyperlinks"] == 1
    hidden = {sheet["name"]: sheet["visibility"] for sheet in payload["sheets"]}
    assert hidden["Hidden"] == "hidden"
    assert hidden["VeryHidden"] == "veryHidden"
    assert payload["properties"]["title"] == "Styled Fixture"
    assert payload["defined_names"] == {"Rate": "Styled!$B$2"}
    assert payload["has_vba"] is False


def test_cli_info_missing_file_returns_2(tmp_path: Path) -> None:
    result = run_cli("info", str(tmp_path / "missing.xlsx"))
    assert result.returncode == 2
    assert "error:" in result.stderr


def test_cli_info_corrupt_file_returns_2(tmp_path: Path) -> None:
    bad = tmp_path / "bad.xlsx"
    bad.write_bytes(b"not a workbook")
    result = run_cli("info", str(bad))
    assert result.returncode == 2
    assert "error:" in result.stderr


def test_cli_convert_preserves_values_and_styles(tmp_path: Path) -> None:
    target = tmp_path / "converted.xlsx"
    result = run_cli("convert", str(ASSETS / "styled.xlsx"), str(target))
    assert result.returncode == 0, result.stderr
    assert "Wrote" in result.stdout
    wb = rp.load_workbook(target, read_only=True)
    try:
        sheet = wb["Styled"]
        assert sheet["A1"].value == "Header"
        assert sheet["A1"].font.bold is True
        assert sheet["A1"].fill.fgColor.rgb == "FFFFFF00"
        assert sheet["D2"].value == "=B2*2"
        assert "A4:C4" in sheet.merged_cells
        assert sheet.hyperlinks[0].target == "https://example.com"
    finally:
        wb.close()


def test_cli_convert_data_only(tmp_path: Path) -> None:
    target = tmp_path / "cached.xlsx"
    result = run_cli("convert", str(ASSETS / "formulas_cached.xlsx"), str(target), "--data-only")
    assert result.returncode == 0, result.stderr
    with rp.load_workbook(target, read_only=True) as wb:
        assert wb["Calc"]["C2"].value == 30
        assert wb["Calc"]["C3"].value == 60


def test_cli_convert_no_styles(tmp_path: Path) -> None:
    target = tmp_path / "plain.xlsx"
    result = run_cli("convert", str(ASSETS / "styled.xlsx"), str(target), "--no-styles")
    assert result.returncode == 0, result.stderr
    with rp.load_workbook(target, read_only=True) as wb:
        assert wb["Styled"]["A1"].value == "Header"
        assert wb["Styled"]["A1"].has_style is False
        assert "A4:C4" in wb["Styled"].merged_cells


def test_cli_convert_missing_source_returns_2(tmp_path: Path) -> None:
    result = run_cli("convert", str(tmp_path / "missing.xlsx"), str(tmp_path / "out.xlsx"))
    assert result.returncode == 2
    assert not (tmp_path / "out.xlsx").exists()


def test_cli_export_csv_default(tmp_path: Path) -> None:
    output = tmp_path / "basic.csv"
    result = run_cli("export-csv", str(ASSETS / "basic.xlsx"), str(output), "--sheet", "Sheet1")
    assert result.returncode == 0, result.stderr
    assert "Exported 9 rows" in result.stdout
    with output.open(encoding="utf-8", newline="") as handle:
        rows = list(csv.reader(handle))
    assert rows[0] == ["id", "name", "active", "score", "joined", "note"]
    assert rows[1][:4] == ["1", "Alice", "True", "98.5"]
    assert rows[2][5] == ""
    assert rows[7][0] == "Total"
    assert rows[7][3] == ""  # cached value is empty for this uncached formula
    assert rows[8][0] == ""


def test_cli_export_csv_formulas(tmp_path: Path) -> None:
    output = tmp_path / "formulas.csv"
    result = run_cli(
        "export-csv",
        str(ASSETS / "basic.xlsx"),
        str(output),
        "--sheet",
        "Sheet1",
        "--formulas",
    )
    assert result.returncode == 0, result.stderr
    with output.open(encoding="utf-8", newline="") as handle:
        rows = list(csv.reader(handle))
    assert rows[7][3] == "=SUM(D2:D6)"
    assert rows[8][0] == "=1+1"


def test_cli_export_csv_by_index_and_delimiter(tmp_path: Path) -> None:
    output = tmp_path / "styled.csv"
    result = run_cli(
        "export-csv",
        str(ASSETS / "styled.xlsx"),
        str(output),
        "--sheet",
        "1",
        "--delimiter",
        ";",
        "--encoding",
        "utf-8",
    )
    assert result.returncode == 0, result.stderr
    with output.open(encoding="utf-8", newline="") as handle:
        rows = list(csv.reader(handle, delimiter=";"))
    assert rows == [["second sheet value"]]


def test_cli_export_csv_cache_values(tmp_path: Path) -> None:
    output = tmp_path / "calc.csv"
    result = run_cli("export-csv", str(ASSETS / "formulas_cached.xlsx"), str(output), "--sheet", "Calc")
    assert result.returncode == 0, result.stderr
    with output.open(encoding="utf-8", newline="") as handle:
        rows = list(csv.reader(handle))
    assert rows[1] == ["10", "20", "30"]
    assert rows[2] == ["", "", "60"]
    assert rows[3] == ["2024-01-02T03:04:05", "text", "big"]


def test_cli_export_csv_errors(tmp_path: Path) -> None:
    output = tmp_path / "x.csv"
    bad_sheet = run_cli("export-csv", str(ASSETS / "basic.xlsx"), str(output), "--sheet", "Nope")
    assert bad_sheet.returncode == 2 and "error:" in bad_sheet.stderr
    bad_delim = run_cli(
        "export-csv", str(ASSETS / "basic.xlsx"), str(output), "--delimiter", "::"
    )
    assert bad_delim.returncode == 2 and "delimiter" in bad_delim.stderr


def test_cli_export_csv_does_not_create_file_on_error(tmp_path: Path) -> None:
    output = tmp_path / "nope.csv"
    result = run_cli("export-csv", str(ASSETS / "basic.xlsx"), str(output), "--sheet", "Missing")
    assert result.returncode == 2
    assert not output.exists()


def test_cli_import_csv(tmp_path: Path) -> None:
    csv_path = tmp_path / "input.csv"
    csv_path.write_text(
        "name,amount,active,note,date\nAlice,12.5,TRUE,hello,2025-01-02\nBob,7,FALSE,,2025-02-03\n",
        encoding="utf-8",
    )
    output = tmp_path / "imported.xlsx"
    result = run_cli("import-csv", str(csv_path), str(output), "--sheet", "Imported")
    assert result.returncode == 0, result.stderr
    assert "Imported 3 rows" in result.stdout
    with rp.load_workbook(output, read_only=True) as wb:
        assert wb.sheetnames == ["Imported"]
        rows = list(wb["Imported"].values)
        assert rows[0] == ("name", "amount", "active", "note", "date")
        assert rows[1] == ("Alice", 12.5, True, "hello", "2025-01-02")
        assert rows[2] == ("Bob", 7, False, None, "2025-02-03")


def test_cli_import_csv_no_header_and_type_inference(tmp_path: Path) -> None:
    csv_path = tmp_path / "raw.csv"
    csv_path.write_text("1,2.5,TRUE,plain\n-3,,FALSE,  spaced  \n", encoding="utf-8")
    output = tmp_path / "raw.xlsx"
    result = run_cli("import-csv", str(csv_path), str(output), "--no-header")
    assert result.returncode == 0, result.stderr
    with rp.load_workbook(output, read_only=True) as wb:
        rows = list(wb["Sheet1"].values)
        assert rows[0] == (1, 2.5, True, "plain")
        assert rows[1] == (-3, None, False, "  spaced  ")


def test_cli_import_csv_large_integer_stays_text(tmp_path: Path) -> None:
    csv_path = tmp_path / "big.csv"
    csv_path.write_text("id,value\n1,123456789012345678901234567890\n", encoding="utf-8")
    output = tmp_path / "big.xlsx"
    result = run_cli("import-csv", str(csv_path), str(output))
    assert result.returncode == 0, result.stderr
    with rp.load_workbook(output, read_only=True) as wb:
        rows = list(wb["Sheet1"].values)
        assert rows[1] == (1, "123456789012345678901234567890")
        assert isinstance(rows[1][1], str)


def test_cli_import_csv_missing_file_returns_2(tmp_path: Path) -> None:
    result = run_cli("import-csv", str(tmp_path / "missing.csv"), str(tmp_path / "out.xlsx"))
    assert result.returncode == 2
    assert "error:" in result.stderr


def test_cli_import_csv_invalid_delimiter_returns_2(tmp_path: Path) -> None:
    csv_path = tmp_path / "input.csv"
    csv_path.write_text("a,b\n1,2\n", encoding="utf-8")
    result = run_cli("import-csv", str(csv_path), str(tmp_path / "out.xlsx"), "--delimiter", "")
    assert result.returncode == 2
    assert "delimiter" in result.stderr


def test_cli_convert_stdout_message_utf8(tmp_path: Path) -> None:
    target = tmp_path / "bảng.xlsx"
    result = run_cli("convert", str(ASSETS / "basic.xlsx"), str(target))
    assert result.returncode == 0, result.stderr
    assert target.exists()
