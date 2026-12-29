"""Generate deterministic sample assets and test fixtures.

Run from the repository root::

    python scripts/generate_assets.py

The script is deterministic: running it twice produces identical workbooks
(apart from ZIP timestamps) and identical CSV/JSON files.
"""

from __future__ import annotations

import csv
import datetime as dt
import io
import json
import os
import random
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
ASSETS = ROOT / "assets"
TESTS_ASSETS = ROOT / "tests" / "assets"

SEED = 20261229
REGIONS = ["North", "South", "East", "West", "Central"]
PRODUCTS = ["Laptop", "Monitor", "Keyboard", "Mouse", "Dock", "Headset", "Webcam"]
STATUSES = ["completed", "completed", "completed", "pending", "cancelled"]


def ensure_dirs() -> None:
    ASSETS.mkdir(exist_ok=True)
    TESTS_ASSETS.mkdir(parents=True, exist_ok=True)


def make_png(path: Path, width: int = 160, height: int = 48) -> None:
    """Create a small branded gradient PNG (requires Pillow)."""
    from PIL import Image, ImageDraw

    image = Image.new("RGB", (width, height), (16, 42, 67))
    pixels = image.load()
    for x in range(width):
        for y in range(height):
            ratio = x / max(width - 1, 1)
            r = int(16 + ratio * 30)
            g = int(42 + ratio * 120)
            b = int(67 + ratio * 80)
            pixels[x, y] = (r, g, b)
    draw = ImageDraw.Draw(image)
    draw.rectangle((6, 8, 34, 40), outline=(255, 255, 255), width=2)
    draw.line((12, 16, 28, 16), fill=(255, 255, 255), width=2)
    draw.line((12, 24, 28, 24), fill=(255, 255, 255), width=2)
    draw.line((12, 32, 22, 32), fill=(255, 255, 255), width=2)
    draw.text((44, 17), "ropenpyxl", fill=(255, 255, 255))
    path.parent.mkdir(parents=True, exist_ok=True)
    image.save(path, format="PNG")


def make_svg(path: Path) -> None:
    svg = """<svg xmlns="http://www.w3.org/2000/svg" width="320" height="96" viewBox="0 0 320 96" role="img" aria-label="ropenpyxl logo">
  <defs>
    <linearGradient id="g" x1="0" y1="0" x2="1" y2="1">
      <stop offset="0" stop-color="#102a43"/>
      <stop offset="1" stop-color="#1f7a8c"/>
    </linearGradient>
  </defs>
  <rect width="320" height="96" rx="18" fill="url(#g)"/>
  <rect x="22" y="24" width="48" height="48" rx="8" fill="none" stroke="#ffffff" stroke-width="3"/>
  <path d="M32 38h28M32 48h28M32 58h16" stroke="#ffffff" stroke-width="3" stroke-linecap="round"/>
  <text x="88" y="59" font-family="Segoe UI, Arial, sans-serif" font-size="30" font-weight="700" fill="#ffffff">ropenpyxl</text>
</svg>
"""
    path.write_text(svg, encoding="utf-8")


def make_sample_csv(path: Path, rows: int = 500) -> list[dict[str, object]]:
    rng = random.Random(SEED)
    start = dt.date(2025, 1, 1)
    records: list[dict[str, object]] = []
    for index in range(1, rows + 1):
        units = rng.randint(1, 40)
        price = round(rng.uniform(9.5, 1499.0), 2)
        records.append(
            {
                "order_id": 10000 + index,
                "order_date": (start + dt.timedelta(days=rng.randint(0, 364))).isoformat(),
                "region": rng.choice(REGIONS),
                "product": rng.choice(PRODUCTS),
                "units": units,
                "unit_price": price,
                "revenue": round(units * price, 2),
                "status": rng.choice(STATUSES),
            }
        )
    with path.open("w", encoding="utf-8", newline="") as handle:
        writer = csv.DictWriter(handle, fieldnames=list(records[0].keys()))
        writer.writeheader()
        writer.writerows(records)
    return records


def make_sample_workbook(path: Path, records: list[dict[str, object]]) -> None:
    import ropenpyxl as rp

    workbook = rp.Workbook(write_only=True, memory_mode="low_memory")
    sheet = workbook.add_worksheet("Sales")
    header = workbook.add_format(
        {
            "bold": True,
            "font_color": "#FFFFFF",
            "bg_color": "#102A43",
            "align": "center",
            "valign": "vcenter",
            "text_wrap": True,
            "border": 1,
            "border_color": "#D9E2EC",
        }
    )
    money = workbook.add_format({"num_format": "#,##0.00", "border": 1, "border_color": "#D9E2EC"})
    integer = workbook.add_format({"num_format": "#,##0", "border": 1, "border_color": "#D9E2EC"})
    date_fmt = workbook.add_format({"num_format": "yyyy-mm-dd", "border": 1, "border_color": "#D9E2EC"})
    text_fmt = workbook.add_format({"border": 1, "border_color": "#D9E2EC"})
    header_names = ["Order ID", "Order Date", "Region", "Product", "Units", "Unit Price", "Revenue", "Status"]
    # Worksheet-level setup must precede data in low-memory/streaming modes.
    sheet.set_column(0, 7, 14)
    sheet.set_column(1, 1, 13)
    sheet.set_column(2, 3, 14)
    sheet.set_column(7, 7, 12)
    sheet.set_row(0, 30)
    sheet.freeze_panes(1, 0)
    sheet.autofilter(0, 0, len(records), 7)
    sheet.append(header_names, format=header)

    def rows():
        for item in records:
            yield [
                item["order_id"],
                dt.date.fromisoformat(str(item["order_date"])),
                item["region"],
                item["product"],
                item["units"],
                item["unit_price"],
                item["revenue"],
                item["status"],
            ]

    # Per-column formats require writing rows cell-by-cell through the public API.
    for row_index, row in enumerate(rows(), start=1):
        sheet.write(row_index, 0, row[0], integer)
        sheet.write(row_index, 1, row[1], date_fmt)
        sheet.write(row_index, 2, row[2], text_fmt)
        sheet.write(row_index, 3, row[3], text_fmt)
        sheet.write(row_index, 4, row[4], integer)
        sheet.write(row_index, 5, row[5], money)
        sheet.write(row_index, 6, row[6], money)
        sheet.write(row_index, 7, row[7], text_fmt)

    summary = workbook.add_worksheet("Summary")
    title = workbook.add_format({"bold": True, "font_size": 16, "font_color": "#102A43"})
    label = workbook.add_format({"bold": True, "border": 1, "border_color": "#D9E2EC"})
    number = workbook.add_format({"num_format": "#,##0.00", "border": 1, "border_color": "#D9E2EC"})
    summary.write(0, 0, "Sales Summary", title)
    summary.write(2, 0, "Metric", label)
    summary.write(2, 1, "Value", label)
    summary.write(3, 0, "Rows", label)
    summary.write_number(3, 1, len(records), workbook.add_format({"num_format": "#,##0", "border": 1, "border_color": "#D9E2EC"}))
    summary.write(4, 0, "Revenue", label)
    summary.write_formula(4, 1, "=SUM(Sales!G2:G501)", number, round(sum(float(r["revenue"]) for r in records), 2))
    summary.write(5, 0, "Average order", label)
    summary.write_formula(5, 1, "=AVERAGE(Sales!G2:G501)", number, round(sum(float(r["revenue"]) for r in records) / len(records), 2))
    summary.write(6, 0, "Best region", label)
    summary.write(6, 1, "North", workbook.add_format({"border": 1, "border_color": "#D9E2EC"}))
    summary.set_column(0, 0, 20)
    summary.set_column(1, 1, 18)
    summary.freeze_panes(2, 0)

    workbook.properties.title = "ropenpyxl Sample Sales"
    workbook.properties.subject = "Generated sample workbook by MintSource"
    workbook.properties.creator = "MintSource"
    workbook.properties.company = "MintSource"
    workbook.properties.keywords = "sales, sample, ropenpyxl, MintSource, Rust Excel, openpyxl alternative"
    workbook.properties.description = (
        "Deterministic sample data for ropenpyxl demos and benchmarks. "
        "Built by MintSource - https://mintsource.dev"
    )
    workbook.defined_names["Revenue"] = "Sales!$G$2:$G$501"
    workbook.save(path)


def make_basic_fixture(path: Path) -> None:
    import openpyxl

    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.title = "Sheet1"
    sheet.append(["id", "name", "active", "score", "joined", "note"])
    sheet.append([1, "Alice", True, 98.5, dt.date(2024, 1, 15), "top"])
    sheet.append([2, "Bob", False, 87.25, dt.date(2024, 2, 20), None])
    sheet.append([3, "Chi", True, 75.0, dt.datetime(2024, 3, 1, 9, 30, 0), "hello"])
    sheet.append([4, "Dũng", True, 100, dt.date(2024, 4, 5), "xin chào"])
    sheet.append([5, None, False, None, None, "last"])
    sheet["A8"] = "Total"
    sheet["D8"] = "=SUM(D2:D6)"
    sheet["A9"] = "=1+1"
    empty = workbook.create_sheet("Empty")
    hidden = workbook.create_sheet("Hidden")
    hidden["A1"] = "secret"
    hidden.sheet_state = "hidden"
    workbook.properties.title = "Basic Fixture"
    workbook.properties.creator = "ropenpyxl tests"
    workbook.properties.subject = "Basic values and formulas"
    from openpyxl.workbook.defined_name import DefinedName

    workbook.defined_names.add(DefinedName("Scores", attr_text="Sheet1!$D$2:$D$6"))
    workbook.save(path)


def make_styled_fixture(path: Path) -> None:
    import openpyxl
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Protection, Side

    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.title = "Styled"
    sheet["A1"] = "Header"
    sheet["A1"].font = Font(
        name="Arial", size=14, bold=True, italic=True, underline="single", strike=True, color="FF112233"
    )
    sheet["A1"].fill = PatternFill("solid", fgColor="FFFFFF00")
    sheet["A1"].border = Border(
        left=Side(style="thin", color="FFFF0000"),
        right=Side(style="medium"),
        top=Side(style="dashed", color="FF00FF00"),
        bottom=Side(style="double"),
    )
    sheet["A1"].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    sheet["A1"].number_format = "@"
    sheet["A1"].protection = Protection(locked=False, hidden=True)

    sheet["B2"] = 1234.567
    sheet["B2"].number_format = "#,##0.00"
    sheet["B2"].font = Font(bold=True, color="FF0055AA")
    sheet["B2"].alignment = Alignment(horizontal="right")
    sheet["B2"].fill = PatternFill("solid", fgColor="FFDDEEFF")

    sheet["C2"] = dt.datetime(2024, 5, 6, 7, 8, 9)
    sheet["C2"].number_format = "yyyy-mm-dd hh:mm:ss"
    sheet["C2"].font = Font(italic=True, underline="double")

    sheet["D2"] = "=B2*2"
    sheet["D2"].font = Font(bold=True, color="FF008000")

    sheet.merge_cells("A4:C4")
    sheet["A4"] = "Merged Title"
    sheet["A4"].font = Font(bold=True, size=12, color="FFFFFFFF")
    sheet["A4"].fill = PatternFill("solid", fgColor="FF334E68")
    sheet["A4"].alignment = Alignment(horizontal="center", vertical="center")

    sheet["A5"] = "Example"
    sheet["A5"].hyperlink = "https://example.com"
    sheet["A5"].style = "Hyperlink"

    sheet["A6"] = "wrapped text"
    sheet["A6"].alignment = Alignment(horizontal="left", vertical="top", wrap_text=True, text_rotation=30, indent=1)
    sheet["B6"] = "unlocked"
    sheet["B6"].protection = Protection(locked=False)
    sheet["C6"] = 0.125
    sheet["C6"].number_format = "0.00%"

    sheet.column_dimensions["A"].width = 24
    sheet.column_dimensions["B"].width = 16
    sheet.row_dimensions[1].height = 28
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = "A1:D2"

    second = workbook.create_sheet("Second")
    second["A1"] = "second sheet value"
    hidden = workbook.create_sheet("Hidden")
    hidden["A1"] = "hidden value"
    hidden.sheet_state = "hidden"
    very = workbook.create_sheet("VeryHidden")
    very["A1"] = "very hidden value"
    very.sheet_state = "veryHidden"

    workbook.properties.title = "Styled Fixture"
    workbook.properties.subject = "Styles, merges, links"
    workbook.properties.creator = "ropenpyxl tests"
    workbook.properties.description = "Used for style preservation tests"
    workbook.properties.keywords = "styles, fixtures"
    workbook.properties.category = "Testing"
    from openpyxl.workbook.defined_name import DefinedName

    workbook.defined_names.add(DefinedName("Rate", attr_text="Styled!$B$2"))
    workbook.save(path)


def make_formulas_fixture(path: Path) -> None:
    import xlsxwriter

    workbook = xlsxwriter.Workbook(str(path))
    sheet = workbook.add_worksheet("Calc")
    header = workbook.add_format({"bold": True, "bg_color": "#DDEBF7", "border": 1})
    money = workbook.add_format({"num_format": "#,##0.00", "border": 1})
    sheet.write_row("A1", ["a", "b", "result"], header)
    sheet.write_number("A2", 10)
    sheet.write_number("B2", 20)
    sheet.write_formula("C2", "=SUM(A2:B2)", money, 30)
    sheet.write_formula("C3", "=C2*2", money, 60)
    sheet.write_formula("C4", '=IF(A2>5,"big","small")', None, "big")
    sheet.write_datetime("A4", dt.datetime(2024, 1, 2, 3, 4, 5), workbook.add_format({"num_format": "yyyy-mm-dd hh:mm:ss"}))
    sheet.write("B4", "text")
    sheet.write_formula("C5", "=C2+C3", None, 90)
    sheet.freeze_panes(1, 0)
    sheet.set_column("A:C", 14)
    workbook.close()


def make_types_fixture(path: Path) -> None:
    import xlsxwriter

    workbook = xlsxwriter.Workbook(str(path))
    sheet = workbook.add_worksheet("Types")
    date_fmt = workbook.add_format({"num_format": "yyyy-mm-dd"})
    datetime_fmt = workbook.add_format({"num_format": "yyyy-mm-dd hh:mm:ss"})
    time_fmt = workbook.add_format({"num_format": "hh:mm:ss"})
    duration_fmt = workbook.add_format({"num_format": "[h]:mm:ss"})
    rows = [
        ("integer", 42, None),
        ("negative", -17, None),
        ("zero", 0, None),
        ("float", 3.14159, None),
        ("big_int", 1234567890123, None),
        ("true", True, None),
        ("false", False, None),
        ("blank", None, None),
        ("empty_text", "", None),
        ("unicode", "Tiếng Việt 日本語 😀", None),
        ("xml_chars", "<tag> & \"quoted\" 'single'", None),
        ("date", dt.date(2024, 12, 31), date_fmt),
        ("datetime", dt.datetime(2024, 6, 15, 14, 30, 45), datetime_fmt),
        ("time", dt.time(23, 59, 58), time_fmt),
        ("duration", 1.5, duration_fmt),
        ("url", "https://example.com/path?q=1", None),
    ]
    sheet.write_row(0, 0, ["label", "value"])
    for index, (label, value, fmt) in enumerate(rows, start=1):
        sheet.write_string(index, 0, label)
        if value is None:
            continue
        if isinstance(value, dt.datetime):
            sheet.write_datetime(index, 1, value, fmt)
        elif isinstance(value, dt.date):
            sheet.write_datetime(index, 1, value, fmt)
        elif isinstance(value, dt.time):
            sheet.write_datetime(index, 1, value, fmt)
        elif label == "duration":
            sheet.write_number(index, 1, value, fmt)
        elif label == "url":
            sheet.write_url(index, 1, value)
        else:
            sheet.write(index, 1, value)
    # A cached formula error result.
    sheet.write_formula("B18", "=1/0", None, "#DIV/0!")
    sheet.write("A18", "formula_error")
    workbook.close()


def make_large_fixture(path: Path, rows: int = 5000) -> None:
    import xlsxwriter

    rng = random.Random(SEED + 1)
    workbook = xlsxwriter.Workbook(str(path), {"constant_memory": True})
    sheet = workbook.add_worksheet("Sales")
    header = workbook.add_format({"bold": True, "bg_color": "#102A43", "font_color": "#FFFFFF"})
    money = workbook.add_format({"num_format": "#,##0.00"})
    date_fmt = workbook.add_format({"num_format": "yyyy-mm-dd"})
    sheet.write_row(0, 0, ["id", "date", "region", "product", "units", "price", "revenue", "status"], header)
    base = dt.date(2025, 1, 1)
    regions = REGIONS
    products = PRODUCTS
    statuses = STATUSES
    for i in range(1, rows + 1):
        units = rng.randint(1, 30)
        price = round(rng.uniform(10, 900), 2)
        sheet.write_number(i, 0, i)
        sheet.write_datetime(i, 1, base + dt.timedelta(days=i % 365), date_fmt)
        sheet.write_string(i, 2, regions[i % len(regions)])
        sheet.write_string(i, 3, products[i % len(products)])
        sheet.write_number(i, 4, units)
        sheet.write_number(i, 5, price, money)
        sheet.write_number(i, 6, round(units * price, 2), money)
        sheet.write_string(i, 7, statuses[i % len(statuses)])
    sheet.freeze_panes(1, 0)
    sheet.set_column(0, 0, 8)
    sheet.set_column(1, 1, 12)
    sheet.set_column(2, 3, 12)
    sheet.set_column(5, 6, 12)
    sheet.set_column(7, 7, 12)
    workbook.close()


def make_ods_fixture(path: Path) -> None:
    """Create a tiny valid OpenDocument spreadsheet to exercise calamine's ODS path."""
    content = """<?xml version="1.0" encoding="UTF-8"?>
<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"
 xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0"
 xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"
 xmlns:office2="urn:oasis:names:tc:opendocument:xmlns:office:1.0" office:version="1.2">
  <office:body><office:spreadsheet>
    <table:table table:name="Sheet1">
      <table:table-row>
        <table:table-cell office:value-type="string"><text:p>name</text:p></table:table-cell>
        <table:table-cell office:value-type="string"><text:p>value</text:p></table:table-cell>
      </table:table-row>
      <table:table-row>
        <table:table-cell office:value-type="string"><text:p>alpha</text:p></table:table-cell>
        <table:table-cell office:value-type="float" office:value="12.5"><text:p>12.5</text:p></table:table-cell>
      </table:table-row>
      <table:table-row>
        <table:table-cell office:value-type="string"><text:p>beta</text:p></table:table-cell>
        <table:table-cell office:value-type="float" office:value="7"><text:p>7</text:p></table:table-cell>
      </table:table-row>
    </table:table>
  </office:spreadsheet></office:body>
</office:document-content>
"""
    manifest = """<?xml version="1.0" encoding="UTF-8"?>
<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.2">
 <manifest:file-entry manifest:full-path="/" manifest:media-type="application/vnd.oasis.opendocument.spreadsheet"/>
 <manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/>
</manifest:manifest>
"""
    with zipfile.ZipFile(path, "w") as archive:
        archive.writestr(
            zipfile.ZipInfo("mimetype"),
            "application/vnd.oasis.opendocument.spreadsheet",
            compress_type=zipfile.ZIP_STORED,
        )
        archive.writestr("META-INF/manifest.xml", manifest, compress_type=zipfile.ZIP_DEFLATED)
        archive.writestr("content.xml", content, compress_type=zipfile.ZIP_DEFLATED)


def main() -> None:
    ensure_dirs()
    make_svg(ASSETS / "logo.svg")
    make_svg(ROOT / "docs" / "logo.svg") if (ROOT / "docs").exists() else None
    make_png(ASSETS / "logo.png")
    make_png(TESTS_ASSETS / "logo.png", 32, 32)
    records = make_sample_csv(ASSETS / "sample_data.csv", 500)
    make_sample_workbook(ASSETS / "sample_sales.xlsx", records)
    make_sample_workbook(TESTS_ASSETS / "sample_sales.xlsx", records[:100])

    make_basic_fixture(TESTS_ASSETS / "basic.xlsx")
    make_styled_fixture(TESTS_ASSETS / "styled.xlsx")
    make_formulas_fixture(TESTS_ASSETS / "formulas_cached.xlsx")
    make_types_fixture(TESTS_ASSETS / "types.xlsx")
    make_large_fixture(TESTS_ASSETS / "large_5000.xlsx")
    make_ods_fixture(TESTS_ASSETS / "minimal.ods")

    manifest = {
        "sample_rows": len(records),
        "files": sorted(
            str(path.relative_to(ROOT)).replace(os.sep, "/")
            for path in list(ASSETS.glob("*")) + list(TESTS_ASSETS.glob("*"))
            if path.is_file()
        ),
    }
    (ASSETS / "manifest.json").write_text(json.dumps(manifest, indent=2), encoding="utf-8")
    (TESTS_ASSETS / "manifest.json").write_text(json.dumps(manifest, indent=2), encoding="utf-8")
    print(f"Generated {len(manifest['files'])} files")


if __name__ == "__main__":
    main()
