"""Quick start: read, write and inspect a workbook in under 30 lines."""

from __future__ import annotations

import tempfile
from pathlib import Path

import ropenpyxl as rp


def main() -> None:
    out_dir = Path(tempfile.mkdtemp(prefix="ropenpyxl-quickstart-"))
    target = out_dir / "quickstart.xlsx"

    wb = rp.Workbook()
    ws = wb.active
    ws.title = "Scores"
    ws.append(["name", "score"])
    ws["A1"].font = rp.Font(bold=True, color="#102A43")
    ws["B1"].font = rp.Font(bold=True, color="#102A43")
    ws["A1"].fill = rp.PatternFill("solid", fgColor="#DDEEFF")
    ws["B1"].fill = rp.PatternFill("solid", fgColor="#DDEEFF")
    ws.append(["Alice", 9.5])
    ws.append(["Bob", 8.25])
    ws["C1"] = "double"
    ws["C2"] = "=B2*2"
    ws["C3"] = "=B3*2"
    ws.column_dimensions["A"].width = 16
    ws.freeze_panes = "A2"
    wb.properties.title = "ropenpyxl quick start"
    wb.save(target)

    with rp.load_workbook(target, read_only=True) as ro:
        sheet = ro["Scores"]
        print("Sheets:", ro.sheetnames)
        print("Dimensions:", sheet.dimensions)
        for row in sheet.iter_rows(values_only=True):
            print(row)
    print("Saved to", target)


if __name__ == "__main__":
    main()
