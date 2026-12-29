"""Copy and edit a styled workbook while preserving untouched styles and formulas."""

from __future__ import annotations

import tempfile
from pathlib import Path

import ropenpyxl as rp
from ropenpyxl.styles import PatternFill


def main() -> None:
    repo_root = Path(__file__).resolve().parents[1]
    source = repo_root / "tests" / "assets" / "styled.xlsx"
    out_dir = Path(tempfile.mkdtemp(prefix="ropenpyxl-styles-"))

    copied = out_dir / "native_copy.xlsx"
    rp.copy_workbook(source, copied)
    print("Native copy:", copied)

    workbook = rp.load_workbook(source)
    sheet = workbook["Styled"]
    print("B2 before:", sheet["B2"].value, "| bold:", sheet["B2"].font.bold, "| format:", sheet["B2"].number_format)
    sheet["B2"] = 2000
    sheet["B2"].fill = PatternFill("solid", fgColor="FFCCFF")
    sheet["C2"].font.bold = True
    output = out_dir / "edited.xlsx"
    workbook.save(output)
    workbook.close()

    with rp.load_workbook(output, read_only=True) as check:
        edited = check["Styled"]
        print("B2 after:", edited["B2"].value, "| fill:", edited["B2"].fill.fgColor.rgb)
        print("Untouched A1 fill:", edited["A1"].fill.fgColor.rgb, "| D2 formula:", edited["D2"].value)
        print("Merged:", [str(r) for r in edited.merged_cells.ranges])
        print("Link:", edited.hyperlinks[0].target)
    print("Edited copy:", output)


if __name__ == "__main__":
    main()
