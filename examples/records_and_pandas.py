"""Record-oriented helpers and optional pandas integration."""

from __future__ import annotations

import tempfile
from pathlib import Path

import ropenpyxl as rp


def main() -> None:
    repo_root = Path(__file__).resolve().parents[1]
    source = repo_root / "assets" / "sample_sales.xlsx"
    out_dir = Path(tempfile.mkdtemp(prefix="ropenpyxl-records-"))

    records = rp.read_records(source, "Sales")
    print(f"Read {len(records)} records; first: {records[0]}")

    normalized = out_dir / "normalized.xlsx"
    rp.write_records(
        (
            {
                "order_id": record["Order ID"],
                "region": record["Region"],
                "revenue": record["Revenue"],
                "status": record["Status"],
            }
            for record in records
        ),
        normalized,
        sheet_name="Orders",
    )
    print("Normalized workbook:", normalized)

    try:
        import pandas as pd
    except ImportError:
        print("pandas is not installed; skipping DataFrame demo")
        return
    frame = rp.read_dataframe(source, "Sales")
    print(frame.groupby("Region")["Revenue"].sum().sort_values(ascending=False))
    summary = frame.groupby("Region", as_index=False)["Revenue"].sum()
    dataframe_path = out_dir / "region_summary.xlsx"
    rp.write_dataframe(summary, dataframe_path, sheet_name="RegionSummary")
    print("DataFrame workbook:", dataframe_path)
    print(rp.read_dataframe(dataframe_path, "RegionSummary"))


if __name__ == "__main__":
    main()
