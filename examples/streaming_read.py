"""Stream rows from a workbook and build a small summary without loading it all."""

from __future__ import annotations

import tempfile
from collections import Counter
from pathlib import Path

import ropenpyxl as rp


def main() -> None:
    repo_root = Path(__file__).resolve().parents[1]
    source = repo_root / "tests" / "assets" / "large_5000.xlsx"
    regions: Counter[str] = Counter()
    revenue = 0.0
    rows = 0

    with rp.load_workbook(source, read_only=True, data_only=True) as workbook:
        sheet = workbook["Sales"]
        print("Dimensions:", sheet.dimensions, "| sheets:", workbook.sheetnames)
        for row in sheet.iter_rows(min_row=2, values_only=True):
            rows += 1
            regions[row[2]] += 1
            revenue += row[6]
    print(f"Rows: {rows:,} | revenue: {revenue:,.2f} | regions: {dict(regions)}")

    # Dictionary records with lazy streaming
    first_two = []
    for record in rp.iter_excel(source, "Sales"):
        first_two.append(record)
        if len(first_two) == 2:
            break
    print("First record:", first_two[0])

    # Write a compact summary workbook
    target = Path(tempfile.mkdtemp(prefix="ropenpyxl-read-")) / "summary.xlsx"
    summary = rp.Workbook(write_only=True)
    out = summary.add_worksheet("Summary")
    out.append(["region", "orders"])
    out.append_rows(([region, count] for region, count in regions.most_common()))
    summary.save(target)
    print("Summary written to", target)


if __name__ == "__main__":
    main()
