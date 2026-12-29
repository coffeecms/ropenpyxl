"""Tests for record helpers, DataFrame adapters, copy_workbook and iter_excel."""

from __future__ import annotations

import datetime as dt
import io
from pathlib import Path

import pytest

import ropenpyxl as rp

from conftest import ASSETS, ROOT


# ---------------------------------------------------------------------------
# read_records / iter_excel / read_excel
# ---------------------------------------------------------------------------


def _clean_records():
    return list(
        rp.iter_excel(
            ASSETS / "basic.xlsx",
            "Sheet1",
            header=0,
            data_only=True,
            max_row=6,
        )
    )


def test_iter_excel_basic() -> None:
    records = _clean_records()
    assert len(records) == 5
    assert records[0]["id"] == 1
    assert records[0]["name"] == "Alice"
    assert records[0]["active"] is True
    assert records[0]["score"] == 98.5
    assert isinstance(records[0]["joined"], dt.datetime)
    assert records[0]["note"] == "top"
    assert records[2]["joined"] == dt.datetime(2024, 3, 1, 9, 30, 0)
    assert records[3]["name"] == "Dũng"
    assert records[4] == {
        "id": 5,
        "name": None,
        "active": False,
        "score": None,
        "joined": None,
        "note": "last",
    }


def test_read_records_and_alias() -> None:
    via_records = rp.read_records(ASSETS / "basic.xlsx", "Sheet1", max_row=6)
    via_excel = rp.read_excel(ASSETS / "basic.xlsx", "Sheet1", max_row=6)
    assert via_records == via_excel == _clean_records()


def test_read_records_skips_blank_rows_by_default() -> None:
    records = rp.read_records(ASSETS / "basic.xlsx", "Sheet1")
    # Rows 2-6, row 8 ("Total"), and row 9 (formula with no cached result).
    # Row 7 is empty and row 9 is all-None in data_only mode, so both are
    # skipped by default.
    assert len(records) == 6
    assert [record["id"] for record in records[:5]] == [1, 2, 3, 4, 5]
    assert records[5]["id"] == "Total"
    assert records[5]["name"] is None
    with_blanks = rp.read_records(ASSETS / "basic.xlsx", "Sheet1", skip_blank_rows=False)
    assert len(with_blanks) == 8
    assert with_blanks[5] == {key: None for key in with_blanks[5]}
    assert with_blanks[6]["id"] == "Total"
    assert with_blanks[7] == {key: None for key in with_blanks[7]}


def test_read_records_header_none_uses_column_letters() -> None:
    records = rp.read_records(ASSETS / "basic.xlsx", "Sheet1", header=None, max_row=2)
    assert len(records) == 2
    assert records[0] == {"A": "id", "B": "name", "C": "active", "D": "score", "E": "joined", "F": "note"}
    assert records[1]["A"] == 1 and records[1]["B"] == "Alice"


def test_read_records_header_offset() -> None:
    records = rp.read_records(ASSETS / "basic.xlsx", "Sheet1", header=1, max_row=4)
    assert len(records) == 2
    # header=1 selects the second row (row 2) as headers, so the keys are
    # the header row's values: 1, Alice, True, 98.5, ...
    assert list(records[0])[:3] == ["1.0", "Alice", "True"]
    assert records[0]["1.0"] == 2
    assert records[0]["Alice"] == "Bob"
    assert records[0]["True"] is False
    assert records[1]["1.0"] == 3
    assert records[1]["Alice"] == "Chi"
    assert records[1]["True"] is True


def test_read_records_custom_headers() -> None:
    records = rp.read_records(
        ASSETS / "basic.xlsx",
        "Sheet1",
        header=["identifier", "full_name"],
        min_row=2,
        max_row=3,
        min_col=1,
        max_col=3,
    )
    assert records[0]["identifier"] == 1
    assert records[0]["full_name"] == "Alice"
    assert "C" not in records[0]
    assert records[0]["Unnamed: 3"] is True


def test_read_records_custom_headers_longer_than_width_are_trimmed() -> None:
    records = rp.read_records(
        ASSETS / "basic.xlsx",
        "Sheet1",
        header=["a", "b", "c", "d"],
        min_row=2,
        max_row=2,
        min_col=1,
        max_col=2,
    )
    assert records == [{"a": 1, "b": "Alice"}]


def test_read_records_subset_bounds() -> None:
    records = rp.read_records(
        ASSETS / "basic.xlsx",
        "Sheet1",
        min_row=2,
        max_row=4,
        min_col=2,
        max_col=4,
    )
    # The first row of the selected rectangle (row 2, columns B:D) supplies
    # the headers: Alice, True, 98.5.
    assert list(records[0]) == ["Alice", "True", "98.5"]
    assert len(records) == 2
    assert records[0]["Alice"] == "Bob"
    assert records[0]["True"] is False
    assert records[0]["98.5"] == 87.25
    assert records[1]["Alice"] == "Chi"
    assert records[1]["True"] is True


def test_read_records_empty_sheet_and_empty_range() -> None:
    assert rp.read_records(ASSETS / "basic.xlsx", "Empty") == []
    assert rp.read_records(ASSETS / "basic.xlsx", "Sheet1", min_row=20) == []


def test_read_records_duplicate_and_blank_headers_are_uniquified() -> None:
    wb = rp.Workbook(write_only=True)
    ws = wb.add_worksheet("S")
    ws.append(["a", "a", None, "a_1", "a"])
    ws.append([1, 2, 3, 4, 5])
    data = wb.to_bytes()
    records = rp.read_records(data, "S")
    assert len(records) == 1
    keys = list(records[0])
    assert len(keys) == len(set(keys)) == 5
    assert keys[0] == "a"
    assert keys[1] == "a_1"
    assert keys[2] == "Unnamed: 3"
    assert sorted(records[0].values(), key=str) == sorted([1, 2, 3, 4, 5], key=str)


def test_read_records_sheet_selection_by_index_and_name() -> None:
    by_name = rp.read_records(ASSETS / "basic.xlsx", "Sheet1", max_row=2)
    by_index = rp.read_records(ASSETS / "basic.xlsx", 0, max_row=2)
    assert by_name == by_index
    assert rp.read_records(ASSETS / "basic.xlsx", "Empty") == []
    with pytest.raises(KeyError):
        rp.read_records(ASSETS / "basic.xlsx", "Missing")
    with pytest.raises(IndexError):
        rp.read_records(ASSETS / "basic.xlsx", 9)
    with pytest.raises(TypeError):
        rp.read_records(ASSETS / "basic.xlsx", True)


def test_read_records_all_sheets_with_sheet_name_none() -> None:
    sheets = rp.read_records(ASSETS / "basic.xlsx", None)
    assert set(sheets) == {"Sheet1", "Empty", "Hidden"}
    assert len(sheets["Sheet1"]) == 6
    assert sheets["Hidden"] == []  # header defaults to row 1 which is "secret"
    assert rp.read_records(ASSETS / "basic.xlsx", None, header=0, skip_blank_rows=False)["Empty"] == []


def test_read_records_hidden_sheet() -> None:
    records = rp.read_records(ASSETS / "basic.xlsx", "Hidden", header=None)
    assert records == [{"A": "secret"}]


def test_read_records_invalid_header_arguments() -> None:
    with pytest.raises(ValueError):
        rp.read_records(ASSETS / "basic.xlsx", "Sheet1", header=-1)
    with pytest.raises(TypeError):
        rp.read_records(ASSETS / "basic.xlsx", "Sheet1", header="id,name")
    with pytest.raises(ValueError):
        rp.read_records(ASSETS / "basic.xlsx", "Sheet1", min_row=0)
    with pytest.raises(ValueError):
        rp.read_records(ASSETS / "basic.xlsx", "Sheet1", min_col=0)


def test_read_records_formula_mode_returns_formula_text() -> None:
    records = rp.read_records(ASSETS / "formulas_cached.xlsx", "Calc", data_only=False)
    assert records[0]["result"] == "=SUM(A2:B2)"
    assert records[1]["result"] == "=C2*2"
    cached = rp.read_records(ASSETS / "formulas_cached.xlsx", "Calc", data_only=True)
    assert cached[0]["result"] == 30
    assert cached[1]["result"] == 60


def test_iter_excel_is_lazy_and_closes_workbook() -> None:
    generator = rp.iter_excel(ASSETS / "large_5000.xlsx", 0)
    first = next(generator)
    assert first["id"] == 1
    second = next(generator)
    assert second["id"] == 2
    generator.close()
    with pytest.raises(StopIteration):
        next(generator)


def test_iter_excel_missing_sheet_raises_on_first_next() -> None:
    generator = rp.iter_excel(ASSETS / "basic.xlsx", "Missing")
    with pytest.raises(KeyError):
        next(generator)


def test_read_records_rejects_bad_source() -> None:
    with pytest.raises((TypeError, ValueError)):
        rp.read_records(123)
    with pytest.raises(FileNotFoundError):
        rp.read_records(ASSETS / "missing.xlsx")


# ---------------------------------------------------------------------------
# write_records / write_excel
# ---------------------------------------------------------------------------


def test_write_records_mappings_to_path(tmp_path: Path) -> None:
    records = [
        {"name": "Alice", "score": 10.5, "active": True},
        {"name": "Bob", "score": 20, "active": False},
        {"name": "Chi", "score": None, "active": True},
    ]
    target = tmp_path / "records.xlsx"
    assert rp.write_records(records, target) is None
    assert rp.read_records(target) == [
        {"name": "Alice", "score": 10.5, "active": True},
        {"name": "Bob", "score": 20.0, "active": False},
        {"name": "Chi", "score": None, "active": True},
    ]


def test_write_records_returns_bytes_when_target_is_none() -> None:
    data = rp.write_excel([{"a": 1, "b": "x"}])
    assert isinstance(data, bytes) and data[:2] == b"PK"
    assert rp.read_records(data) == [{"a": 1.0, "b": "x"}]


def test_write_records_file_object(tmp_path: Path) -> None:
    buffer = io.BytesIO()
    rp.write_records([{"a": 1}], buffer)
    assert rp.read_records(buffer.getvalue()) == [{"a": 1.0}]


def test_write_records_columns_selection_reorder_and_missing() -> None:
    records = [{"a": 1, "b": 2, "c": 3}, {"a": 4, "c": 6}]
    data = rp.write_records(records, columns=["c", "a", "missing"])
    assert rp.read_records(data) == [
        {"c": 3.0, "a": 1.0, "missing": None},
        {"c": 6.0, "a": 4.0, "missing": None},
    ]


def test_write_records_sequences_with_and_without_header() -> None:
    rows = [[1, "a"], [2, "b"]]
    data = rp.write_records(rows, header=False)
    # Numbers are stored as Excel doubles, so the first row's 1 becomes the header "1.0".
    assert rp.read_records(data, header=0) == [{"1.0": 2.0, "a": "b"}]
    data2 = rp.write_records(rows, columns=["id", "name"], header=False)
    # Without a header row, columns only selects/writes the sequence data;
    # reading with header=None exposes raw column letters.
    assert rp.read_records(data2, header=None) == [
        {"A": 1.0, "B": "a"},
        {"A": 2.0, "B": "b"},
    ]
    data3 = rp.write_records(rows, columns=["id", "name"], header=True)
    assert rp.read_records(data3) == [
        {"id": 1.0, "name": "a"},
        {"id": 2.0, "name": "b"},
    ]


def test_write_records_empty_inputs() -> None:
    assert rp.read_records(rp.write_records([], columns=["a", "b"])) == []
    data_empty = rp.write_records([])
    assert rp.read_records(data_empty) == []
    data_header_only = rp.write_records([], columns=["x"], header=False)
    assert rp.read_records(data_header_only, header=None) == []


def test_write_records_generator_input() -> None:
    data = rp.write_records(({"n": i} for i in range(5)))
    assert [record["n"] for record in rp.read_records(data)] == [0, 1, 2, 3, 4]


def test_write_records_mixed_record_types_rejected() -> None:
    def bad_after_mapping():
        yield {"a": 1}
        yield [1, 2]

    def bad_after_sequence():
        yield [1, 2]
        yield {"a": 1}

    with pytest.raises(TypeError, match="all records must be mappings"):
        rp.write_records(bad_after_mapping())
    with pytest.raises(TypeError, match="all records must be sequences"):
        rp.write_records(bad_after_sequence())
    with pytest.raises(TypeError):
        rp.write_records(["not-a-row-or-mapping"])


def test_write_records_custom_sheet_name_and_standard_mode() -> None:
    data = rp.write_records([{"a": 1}], sheet_name="Data", memory_mode="standard")
    assert rp.load_workbook(data, read_only=True).sheetnames == ["Data"]


def test_write_records_invalid_memory_mode() -> None:
    with pytest.raises(ValueError):
        rp.write_records([{"a": 1}], memory_mode="warp")


# ---------------------------------------------------------------------------
# copy_workbook
# ---------------------------------------------------------------------------


def test_copy_workbook_preserves_values_formulas_styles_merges_links(tmp_path: Path) -> None:
    target = tmp_path / "copy.xlsx"
    assert rp.copy_workbook(ASSETS / "styled.xlsx", target) is None
    with rp.load_workbook(target, read_only=True) as copied:
        assert copied.sheetnames == ["Styled", "Second", "Hidden", "VeryHidden"]
        styled = copied["Styled"]
        assert styled["A1"].value == "Header"
        assert styled["A1"].font.bold is True and styled["A1"].font.color.rgb == "FF112233"
        assert styled["A1"].fill.fgColor.rgb == "FFFFFF00"
        assert styled["B2"].number_format == "#,##0.00"
        assert styled["D2"].value == "=B2*2"
        assert "A4:C4" in styled.merged_cells
        assert styled.hyperlinks[0].target == "https://example.com"
        assert copied["Hidden"].sheet_state == "hidden"
        assert copied["VeryHidden"].sheet_state == "veryHidden"
        assert copied.properties.title == "Styled Fixture"
        assert copied.defined_names == {"Rate": "Styled!$B$2"}


def test_copy_workbook_to_bytes_and_file_object() -> None:
    data = rp.copy_workbook(ASSETS / "basic.xlsx")
    assert isinstance(data, bytes)
    assert rp.read_records(data, "Sheet1", max_row=2)[0]["name"] == "Alice"
    buffer = io.BytesIO()
    assert rp.copy_workbook(ASSETS / "basic.xlsx", buffer) is None
    assert rp.read_records(buffer.getvalue(), "Sheet1", max_row=2)[0]["name"] == "Alice"


def test_copy_workbook_without_styles() -> None:
    data = rp.copy_workbook(ASSETS / "styled.xlsx", preserve_styles=False)
    wb = rp.load_workbook(data, read_only=True)
    try:
        header = wb["Styled"]["A1"]
        assert header.value == "Header"
        assert header.font.bold is False
        assert header.has_style is False
        # Structural metadata still survives.
        assert "A4:C4" in wb["Styled"].merged_cells
        assert wb["Styled"].hyperlinks[0].target == "https://example.com"
    finally:
        wb.close()


def test_copy_workbook_data_only_replaces_formulas() -> None:
    data = rp.copy_workbook(ASSETS / "formulas_cached.xlsx", data_only=True)
    wb = rp.load_workbook(data, read_only=True)
    try:
        sheet = wb["Calc"]
        assert sheet["C2"].value == 30
        assert sheet["C3"].value == 60
        assert sheet["C4"].value == "big"
        assert sheet["C5"].value == 90
    finally:
        wb.close()


def test_copy_workbook_without_formulas() -> None:
    data = rp.copy_workbook(
        ASSETS / "basic.xlsx", preserve_formulas=False, preserve_styles=False
    )
    with rp.load_workbook(data, read_only=True) as wb:
        assert wb["Sheet1"]["D8"].value is None
        assert wb["Sheet1"]["A9"].value is None
        assert wb["Sheet1"]["B2"].value == "Alice"


def test_copy_workbook_preserve_vba_is_byte_identical(tmp_path: Path) -> None:
    source = tmp_path / "macro.xlsm"
    payload = (ASSETS / "basic.xlsx").read_bytes()
    source.write_bytes(payload)
    data = rp.copy_workbook(source, preserve_vba=True)
    assert data == payload
    target = tmp_path / "macro_copy.xlsm"
    assert rp.copy_workbook(source, target, preserve_vba=True) is None
    assert target.read_bytes() == payload
    # Copying onto itself is a safe no-op.
    assert rp.copy_workbook(source, source, preserve_vba=True) is None
    assert source.read_bytes() == payload


def test_copy_workbook_preserve_vba_requires_path() -> None:
    with pytest.raises(ValueError, match="filesystem path"):
        rp.copy_workbook(b"not a path", preserve_vba=True)
    with pytest.raises(ValueError, match="filesystem path"):
        rp.copy_workbook(io.BytesIO(b"x"), preserve_vba=True)


def test_copy_workbook_invalid_source() -> None:
    with pytest.raises(FileNotFoundError):
        rp.copy_workbook(ASSETS / "missing.xlsx")
    with pytest.raises(ValueError):
        rp.copy_workbook(b"garbage")


# ---------------------------------------------------------------------------
# pandas adapters
# ---------------------------------------------------------------------------


pd = pytest.importorskip("pandas")


def test_read_dataframe_basic() -> None:
    frame = rp.read_dataframe(ROOT / "assets" / "sample_sales.xlsx", "Sales")
    assert list(frame.columns) == [
        "Order ID",
        "Order Date",
        "Region",
        "Product",
        "Units",
        "Unit Price",
        "Revenue",
        "Status",
    ]
    assert len(frame) == 500
    assert frame.iloc[0]["Order ID"] == 10001
    assert set(frame["Region"]).issubset({"North", "South", "East", "West", "Central"})
    assert frame["Units"].sum() == int(frame["Units"].sum())


def test_read_dataframe_custom_subset() -> None:
    frame = rp.read_dataframe(ASSETS / "basic.xlsx", "Sheet1", max_row=4)
    assert list(frame.columns) == ["id", "name", "active", "score", "joined", "note"]
    assert len(frame) == 3
    assert frame.iloc[0]["name"] == "Alice"
    assert frame.iloc[2]["name"] == "Chi"


def test_read_dataframe_missing_sheet() -> None:
    with pytest.raises(KeyError):
        rp.read_dataframe(ASSETS / "basic.xlsx", "Nope")


def test_write_dataframe_and_read_back() -> None:
    frame = pd.DataFrame(
        {
            "id": [1, 2, 3],
            "name": ["Alice", "Bob", None],
            "score": [9.5, None, 7.25],
            "active": [True, False, True],
            "when": [dt.datetime(2024, 1, 1), pd.NaT, dt.datetime(2024, 3, 1, 12, 0)],
        }
    )
    data = rp.write_dataframe(frame)
    assert isinstance(data, bytes)
    back = rp.read_dataframe(data)
    assert list(back.columns) == ["id", "name", "score", "active", "when"]
    assert len(back) == 3
    assert back.iloc[0]["id"] == 1
    assert back.iloc[0]["score"] == 9.5
    # Missing numeric values round-trip as empty cells and pandas represents
    # them as NaN/NaT in numeric/datetime columns.
    assert pd.isna(back.iloc[1]["score"])
    assert back.iloc[0]["name"] == "Alice"
    assert back.iloc[1]["name"] == "Bob"
    # pandas 2.x keeps None for object columns; pandas 3.x may use NaN.
    assert back.iloc[2]["name"] is None or pd.isna(back.iloc[2]["name"])
    assert pd.isna(back.iloc[1]["when"])
    assert bool(back.iloc[0]["active"]) is True
    assert bool(back.iloc[1]["active"]) is False


def test_write_dataframe_with_index_and_selected_columns(tmp_path: Path) -> None:
    frame = pd.DataFrame({"a": [1, 2], "b": [3, 4], "c": [5, 6]}, index=["r1", "r2"])
    target = tmp_path / "df.xlsx"
    rp.write_dataframe(frame, target, sheet_name="Frame", index=True, columns=["c", "a"])
    back = rp.read_dataframe(target, "Frame")
    assert list(back.columns) == ["index", "c", "a"]
    assert back["index"].tolist() == ["r1", "r2"]
    assert back["c"].tolist() == [5.0, 6.0]
    assert back["a"].tolist() == [1.0, 2.0]


def test_write_dataframe_no_header_and_empty(tmp_path: Path) -> None:
    frame = pd.DataFrame({"a": [1, 2], "b": ["x", "y"]})
    data = rp.write_dataframe(frame, header=False)
    assert rp.read_records(data, header=None) == [
        {"A": 1.0, "B": "x"},
        {"A": 2.0, "B": "y"},
    ]
    empty = pd.DataFrame(columns=["a", "b"])
    data_empty = rp.write_dataframe(empty)
    assert rp.read_records(data_empty) == []
    data_empty_no_header = rp.write_dataframe(empty, header=False)
    assert rp.read_records(data_empty_no_header, header=None) == []


def test_write_dataframe_rejects_non_dataframe() -> None:
    with pytest.raises(TypeError, match="pandas DataFrame"):
        rp.write_dataframe([{"a": 1}])  # type: ignore[arg-type]


def test_write_dataframe_to_file_object_and_invalid_memory_mode() -> None:
    frame = pd.DataFrame({"a": [1, 2]})
    buffer = io.BytesIO()
    rp.write_dataframe(frame, buffer)
    assert len(rp.read_records(buffer.getvalue())) == 2
    with pytest.raises(ValueError):
        rp.write_dataframe(frame, memory_mode="warp")


def test_read_dataframe_empty_sheet() -> None:
    frame = rp.read_dataframe(ASSETS / "basic.xlsx", "Empty")
    assert isinstance(frame, pd.DataFrame)
    assert len(frame) == 0
