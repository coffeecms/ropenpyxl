"""Stream 100,000 rows to an Excel workbook with flat memory usage."""

from __future__ import annotations

import tempfile
from pathlib import Path

import ropenpyxl as rp


def main() -> None:
    target = Path(tempfile.mkdtemp(prefix="ropenpyxl-stream-")) / "orders.xlsx"
    workbook = rp.Workbook(write_only=True, memory_mode="low_memory")
    sheet = workbook.add_worksheet("Orders")
    header = workbook.add_format(
        {"bold": True, "bg_color": "#102A43", "font_color": "#FFFFFF", "border": 1}
    )
    money = workbook.add_format({"num_format": "#,##0.00"})

    # Worksheet setup must precede data in low-memory modes.
    sheet.set_column(0, 0, 10)
    sheet.set_column(1, 1, 22)
    sheet.set_column(2, 2, 14, money)
    sheet.freeze_panes(1, 0)
    sheet.append(["Order ID", "Customer", "Revenue", "Formula"], format=header)
    sheet.append_rows(
        (
            [index, f"Customer {index:06d}", round(index * 1.25, 2), f"=C{index + 1}*2"]
            for index in range(1, 100_001)
        )
    )
    sheet.autofilter(0, 0, 100_000, 3)
    workbook.properties.title = "Streaming orders"
    workbook.save(target)
    print(f"Wrote {target} ({target.stat().st_size / 1024:.0f} KB)")


if __name__ == "__main__":
    main()
