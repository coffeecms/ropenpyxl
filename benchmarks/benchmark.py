"""Reproducible benchmark of ropenpyxl against openpyxl and XlsxWriter.

Usage::

    python benchmarks/benchmark.py                 # 100,000 rows x 10 columns
    python benchmarks/benchmark.py --quick         # 10,000 rows x 10 columns
    python benchmarks/benchmark.py --rows 250000 --skip-slow

The script writes a Markdown report (``benchmarks/results/latest.md``) and a
JSON file (``benchmarks/results/latest.json``) by default.
"""

from __future__ import annotations

import argparse
import datetime as dt
import gc
import json
import os
import platform
import sys
import tempfile
import time
from pathlib import Path
from typing import Any, Callable

import ropenpyxl as rp

try:
    import psutil
except ImportError:  # pragma: no cover
    psutil = None

ROOT = Path(__file__).resolve().parents[1]
RESULTS_DIR = ROOT / "benchmarks" / "results"
REGIONS = ["North", "South", "East", "West", "Central"]
PRODUCTS = ["Laptop", "Monitor", "Keyboard", "Mouse", "Dock", "Headset", "Webcam"]
HEADERS = [
    "id",
    "name",
    "region",
    "product",
    "units",
    "price",
    "revenue",
    "active",
    "note",
    "double_revenue",
]


def build_rows(rows: int) -> list[list[Any]]:
    data: list[list[Any]] = []
    for index in range(rows):
        units = (index % 40) + 1
        price = round(9.5 + (index % 1500) * 0.73, 2)
        excel_row = index + 2
        data.append(
            [
                index + 1,
                f"Customer {index:07d}",
                REGIONS[index % len(REGIONS)],
                PRODUCTS[index % len(PRODUCTS)],
                units,
                price,
                round(units * price, 2),
                index % 3 == 0,
                f"order note {index % 100}",
                f"=E{excel_row}*F{excel_row}",
            ]
        )
    return data


def rss_mb() -> float:
    if psutil is None:
        return 0.0
    return psutil.Process(os.getpid()).memory_info().rss / (1024 * 1024)


def timed(fn: Callable[[], Any]) -> tuple[float, Any]:
    gc.collect()
    before = rss_mb()
    start = time.perf_counter()
    result = fn()
    elapsed = time.perf_counter() - start
    after = rss_mb()
    return elapsed, {"result": result, "rss_before_mb": before, "rss_after_mb": after}


# ---------------------------------------------------------------------------
# Write benchmarks
# ---------------------------------------------------------------------------


def write_ours(path: Path, rows: list[list[Any]], mode: str = "low_memory") -> int:
    workbook = rp.Workbook(write_only=True, memory_mode=mode)
    sheet = workbook.add_worksheet("Data")
    sheet.set_column(0, 0, 10)
    sheet.set_column(1, 1, 22)
    sheet.set_column(8, 8, 20)
    sheet.freeze_panes(1, 0)
    sheet.append(HEADERS)
    sheet.append_rows(rows)
    workbook.save(path)
    return len(rows) + 1


def write_xlsxwriter(path: Path, rows: list[list[Any]]) -> int:
    import xlsxwriter

    workbook = xlsxwriter.Workbook(str(path), {"constant_memory": True})
    sheet = workbook.add_worksheet("Data")
    sheet.set_column(0, 0, 10)
    sheet.set_column(1, 1, 22)
    sheet.set_column(8, 8, 20)
    sheet.freeze_panes(1, 0)
    sheet.write_row(0, 0, HEADERS)
    for index, row in enumerate(rows, start=1):
        sheet.write_row(index, 0, row)
    workbook.close()
    return len(rows) + 1


def write_openpyxl(path: Path, rows: list[list[Any]]) -> int:
    import openpyxl

    workbook = openpyxl.Workbook(write_only=True)
    sheet = workbook.create_sheet("Data")
    sheet.freeze_panes = "A2"
    sheet.append(HEADERS)
    for row in rows:
        sheet.append(row)
    workbook.save(path)
    return len(rows) + 1


def write_openpyxl_normal(path: Path, rows: list[list[Any]]) -> int:
    import openpyxl

    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.title = "Data"
    sheet.append(HEADERS)
    for row in rows:
        sheet.append(row)
    workbook.save(path)
    return len(rows) + 1


# ---------------------------------------------------------------------------
# Read benchmarks
# ---------------------------------------------------------------------------


def read_ours(path: Path, data_only: bool = True) -> dict[str, Any]:
    cells = 0
    numeric_total = 0.0
    with rp.load_workbook(path, read_only=True, data_only=data_only) as workbook:
        sheet = workbook["Data"]
        for row in sheet.iter_rows(values_only=True):
            cells += len(row)
            for value in row:
                if isinstance(value, (int, float)) and not isinstance(value, bool):
                    numeric_total += value
    return {"cells": cells, "numeric_total": round(numeric_total, 2)}


def read_openpyxl(path: Path, read_only: bool, data_only: bool = True) -> dict[str, Any]:
    import openpyxl

    workbook = openpyxl.load_workbook(path, read_only=read_only, data_only=data_only)
    sheet = workbook["Data"]
    cells = 0
    numeric_total = 0.0
    for row in sheet.iter_rows(values_only=True):
        cells += len(row)
        for value in row:
            if isinstance(value, (int, float)) and not isinstance(value, bool):
                numeric_total += value
    workbook.close()
    return {"cells": cells, "numeric_total": round(numeric_total, 2)}


# ---------------------------------------------------------------------------
# Runner
# ---------------------------------------------------------------------------


def _versions() -> dict[str, str]:
    versions = {"ropenpyxl": rp.__version__, "python": platform.python_version()}
    try:
        import openpyxl

        versions["openpyxl"] = openpyxl.__version__
    except ImportError:
        versions["openpyxl"] = "not installed"
    try:
        import xlsxwriter

        versions["XlsxWriter"] = xlsxwriter.__version__
    except ImportError:
        versions["XlsxWriter"] = "not installed"
    versions["platform"] = platform.platform()
    return versions


def run(rows_count: int, skip_slow: bool, workdir: Path) -> dict[str, Any]:
    rows = build_rows(rows_count)
    cells = rows_count * len(HEADERS)
    print(f"Prepared {rows_count:,} rows x {len(HEADERS)} columns ({cells:,} cells)")
    results: list[dict[str, Any]] = []

    def record(group: str, engine: str, mode: str, elapsed: float, info: dict[str, Any]) -> None:
        results.append(
            {
                "group": group,
                "engine": engine,
                "mode": mode,
                "seconds": round(elapsed, 4),
                "rows": rows_count,
                "cells": cells,
                "rss_before_mb": round(info["rss_before_mb"], 1),
                "rss_after_mb": round(info["rss_after_mb"], 1),
            }
        )
        print(f"  {group:5s} {engine:22s} {mode:22s} {elapsed:8.3f}s")

    # ----- writes -----
    ours_path = workdir / "ours_low_memory.xlsx"
    elapsed, info = timed(lambda: write_ours(ours_path, rows, "low_memory"))
    record("write", "ropenpyxl", "write_only low_memory", elapsed, info)

    ours_std_path = workdir / "ours_standard.xlsx"
    elapsed, info = timed(lambda: write_ours(ours_std_path, rows, "standard"))
    record("write", "ropenpyxl", "write_only standard", elapsed, info)

    xw_path = workdir / "xlsxwriter.xlsx"
    try:
        elapsed, info = timed(lambda: write_xlsxwriter(xw_path, rows))
        record("write", "XlsxWriter", "constant_memory", elapsed, info)
    except ImportError:
        print("  XlsxWriter not installed; skipping")

    opx_wo_path = workdir / "openpyxl_write_only.xlsx"
    try:
        elapsed, info = timed(lambda: write_openpyxl(opx_wo_path, rows))
        record("write", "openpyxl", "write_only", elapsed, info)
    except ImportError:
        print("  openpyxl not installed; skipping")

    if not skip_slow:
        opx_norm_path = workdir / "openpyxl_normal.xlsx"
        elapsed, info = timed(lambda: write_openpyxl_normal(opx_norm_path, rows))
        record("write", "openpyxl", "default (in-memory)", elapsed, info)

    # ----- reads (all against the same ropenpyxl-generated file) -----
    read_source = ours_path
    elapsed, info = timed(lambda: read_ours(read_source, data_only=True))
    record("read", "ropenpyxl", "read_only values_only", elapsed, info)
    baseline_total = info["result"]["numeric_total"]

    elapsed, info = timed(lambda: read_ours(read_source, data_only=False))
    assert info["result"]["cells"] == (rows_count + 1) * len(HEADERS)
    record("read", "ropenpyxl", "read_only formulas", elapsed, info)

    try:
        elapsed, info = timed(lambda: read_openpyxl(read_source, read_only=True, data_only=True))
        assert info["result"]["cells"] == (rows_count + 1) * len(HEADERS)
        record("read", "openpyxl", "read_only", elapsed, info)
    except ImportError:
        print("  openpyxl not installed; skipping")

    if not skip_slow:
        try:
            elapsed, info = timed(lambda: read_openpyxl(read_source, read_only=False, data_only=True))
            record("read", "openpyxl", "default (in-memory)", elapsed, info)
        except ImportError:
            print("  openpyxl not installed; skipping")

    write_ours_seconds = next(r["seconds"] for r in results if r["group"] == "write" and r["mode"] == "write_only low_memory")
    read_ours_seconds = next(r["seconds"] for r in results if r["group"] == "read" and r["mode"] == "read_only values_only")
    for item in results:
        baseline = write_ours_seconds if item["group"] == "write" else read_ours_seconds
        item["relative_to_ropenpyxl"] = round(item["seconds"] / baseline, 2)
        if item["engine"] == "ropenpyxl":
            item["speedup_vs_ropenpyxl"] = 1.0
        else:
            item["speedup_vs_ropenpyxl"] = round(item["seconds"] / baseline, 2)
        item["cells_per_second"] = round(cells / item["seconds"]) if item["seconds"] > 0 else 0

    return {
        "generated_at": dt.datetime.now(dt.timezone.utc).isoformat(timespec="seconds"),
        "rows": rows_count,
        "columns": len(HEADERS),
        "cells": cells,
        "file_size_bytes": {
            "ropenpyxl_low_memory": ours_path.stat().st_size if ours_path.exists() else None,
            "ropenpyxl_standard": ours_std_path.stat().st_size if ours_std_path.exists() else None,
            "xlsxwriter": xw_path.stat().st_size if xw_path.exists() else None,
        },
        "versions": _versions(),
        "results": results,
    }


def render_markdown(report: dict[str, Any]) -> str:
    lines: list[str] = []
    lines.append("# ropenpyxl benchmark results")
    lines.append("")
    lines.append(f"Generated: `{report['generated_at']}`")
    lines.append("")
    lines.append(f"- Dataset: **{report['rows']:,} rows x {report['columns']} columns** ({report['cells']:,} cells)")
    for name, version in report["versions"].items():
        lines.append(f"- {name}: `{version}`")
    lines.append("")
    lines.append("Times are wall-clock seconds for the complete operation (including workbook save/load).")
    lines.append("`Speedup` compares each engine against the corresponding ropenpyxl streaming mode.")
    lines.append("")
    for group, title in (("write", "Write"), ("read", "Read")):
        items = [r for r in report["results"] if r["group"] == group]
        if not items:
            continue
        lines.append(f"## {title}")
        lines.append("")
        lines.append("| Engine | Mode | Time (s) | Cells/s | Speedup vs ropenpyxl | RSS before -> after (MB) |")
        lines.append("|---|---|---:|---:|---:|---:|")
        for item in sorted(items, key=lambda r: r["seconds"]):
            lines.append(
                "| {engine} | {mode} | {seconds:.3f} | {cps:,} | {speedup:.2f}x | {before:.0f} -> {after:.0f} |".format(
                    engine=item["engine"],
                    mode=item["mode"],
                    seconds=item["seconds"],
                    cps=item["cells_per_second"],
                    speedup=item["speedup_vs_ropenpyxl"],
                    before=item["rss_before_mb"],
                    after=item["rss_after_mb"],
                )
            )
        lines.append("")
    lines.append("## File sizes")
    lines.append("")
    lines.append("| Writer | Size (bytes) |")
    lines.append("|---|---:|")
    for name, size in report["file_size_bytes"].items():
        lines.append(f"| {name} | {size:,} |" if size is not None else f"| {name} | n/a |")
    lines.append("")
    lines.append("## Notes")
    lines.append("")
    lines.append("- The read benchmark uses the same ropenpyxl-generated workbook for every reader.")
    lines.append("- RSS is resident set size sampled before and after each timed block and is indicative only;")
    lines.append("  Python's allocator and the operating system may retain freed memory between runs.")
    lines.append("- Results depend on CPU, storage, Python build and library versions; run `python benchmarks/benchmark.py`")
    lines.append("  on your own hardware before making purchasing or migration decisions.")
    lines.append("")
    return "\n".join(lines)


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--rows", type=int, default=100_000, help="number of data rows (default 100000)")
    parser.add_argument("--quick", action="store_true", help="use 10000 rows")
    parser.add_argument("--skip-slow", action="store_true", help="skip openpyxl default in-memory benchmarks")
    parser.add_argument("--output-dir", type=Path, default=RESULTS_DIR)
    parser.add_argument("--keep-files", action="store_true", help="keep generated workbooks in output dir")
    args = parser.parse_args(argv)
    rows_count = 10_000 if args.quick else args.rows
    if rows_count < 10:
        parser.error("--rows must be at least 10")
    args.output_dir.mkdir(parents=True, exist_ok=True)
    kit = tempfile.TemporaryDirectory(prefix="ropenpyxl-bench-")
    workdir = Path(kit.name)
    try:
        report = run(rows_count, args.skip_slow, workdir)
        markdown = render_markdown(report)
        (args.output_dir / "latest.md").write_text(markdown + "\n", encoding="utf-8")
        (args.output_dir / "latest.json").write_text(json.dumps(report, indent=2) + "\n", encoding="utf-8")
        if args.keep_files:
            for item in workdir.iterdir():
                if item.is_file():
                    (args.output_dir / item.name).write_bytes(item.read_bytes())
        print(f"\nWrote {args.output_dir / 'latest.md'} and latest.json")
        print()
        print(markdown)
        return 0
    finally:
        kit.cleanup()


if __name__ == "__main__":
    raise SystemExit(main())
