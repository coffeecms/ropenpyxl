"""Command line interface for ropenpyxl.

Commands::

    ropenpyxl info workbook.xlsx [--json]
    ropenpyxl convert source.xlsx output.xlsx [--data-only]
    ropenpyxl export-csv workbook.xlsx output.csv [--sheet NAME]
    ropenpyxl import-csv data.csv output.xlsx [--sheet NAME] [--no-header]
"""

from __future__ import annotations

import argparse
import csv
import datetime as dt
import io
import json
import re
import sys
from pathlib import Path
from typing import Any, Sequence

from . import __version__
from .readonly import load_workbook
from .records import copy_workbook
from .workbook import DocumentProperties, Workbook

_INT_RE = re.compile(r"^[+-]?[0-9]+$")
_FLOAT_RE = re.compile(r"^[+-]?(?:[0-9]+\.[0-9]*|\.[0-9]+|[0-9]+)(?:[eE][+-]?[0-9]+)?$")


def _build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="ropenpyxl",
        description="Ultra-fast Excel inspection, conversion, CSV import/export and copy tool.",
    )
    parser.add_argument("--version", action="version", version=f"ropenpyxl {__version__}")
    sub = parser.add_subparsers(dest="command", required=True)

    info = sub.add_parser("info", help="show workbook metadata and sheet dimensions")
    info.add_argument("file", help="input workbook (.xlsx, .xlsm, .xlsb, .xls, .ods)")
    info.add_argument("--json", action="store_true", help="emit machine-readable JSON")

    convert = sub.add_parser("convert", help="copy a workbook at native speed")
    convert.add_argument("source")
    convert.add_argument("target")
    convert.add_argument(
        "--data-only",
        action="store_true",
        help="replace formulas with their cached values",
    )
    convert.add_argument(
        "--no-styles",
        action="store_true",
        help="drop cell styles instead of preserving them",
    )

    export = sub.add_parser("export-csv", help="export one worksheet to CSV")
    export.add_argument("workbook")
    export.add_argument("output")
    export.add_argument("--sheet", default="0", help="sheet name or zero-based index (default 0)")
    export.add_argument("--delimiter", default=",", help="field delimiter (default ',')")
    export.add_argument("--encoding", default="utf-8", help="output encoding (default utf-8)")
    export.add_argument(
        "--formulas",
        action="store_true",
        help="export formula text instead of cached values",
    )

    import_csv = sub.add_parser("import-csv", help="import a CSV file into a new xlsx workbook")
    import_csv.add_argument("input")
    import_csv.add_argument("output")
    import_csv.add_argument("--sheet", default="Sheet1")
    import_csv.add_argument("--delimiter", default=",")
    import_csv.add_argument("--encoding", default="utf-8-sig")
    import_csv.add_argument(
        "--no-header",
        action="store_true",
        help="infer types on every row including the first",
    )
    return parser


def _select_sheet_name(workbook: Any, spec: str) -> str:
    names = workbook.sheetnames
    if spec in names:
        return spec
    lowered = spec.lower()
    for name in names:
        if name.lower() == lowered:
            return name
    try:
        index = int(spec)
    except ValueError as exc:
        raise KeyError(f"worksheet {spec!r} does not exist") from exc
    if not 0 <= index < len(names):
        raise IndexError(f"sheet index {index} out of range for {len(names)} sheets")
    return names[index]


def _collect_info(path: str) -> dict[str, Any]:
    workbook = load_workbook(path, read_only=True, data_only=True)
    try:
        sheets = []
        for sheet in workbook.worksheets:
            sheets.append(
                {
                    "name": sheet.title,
                    "visibility": sheet.sheet_state,
                    "max_row": sheet.max_row,
                    "max_column": sheet.max_column,
                    "dimensions": sheet.dimensions,
                    "merged_ranges": [str(item) for item in sheet.merged_cells.ranges],
                    "hyperlinks": len(sheet.hyperlinks),
                }
            )
        props = workbook.properties
        properties = {field: getattr(props, field) for field in DocumentProperties._FIELDS}
        return {
            "file": str(path),
            "sheets": sheets,
            "properties": properties,
            "defined_names": dict(workbook.defined_names),
            "has_vba": workbook.has_vba,
        }
    finally:
        workbook.close()


def _cmd_info(args: argparse.Namespace) -> int:
    info = _collect_info(args.file)
    if args.json:
        json.dump(info, sys.stdout, ensure_ascii=False, indent=2, default=str)
        sys.stdout.write("\n")
        return 0
    print(f"File: {info['file']}")
    print(f"Sheets: {len(info['sheets'])}")
    for sheet in info["sheets"]:
        print(
            f"  - {sheet['name']} [{sheet['visibility']}]: "
            f"{sheet['dimensions']} ({sheet['max_row']} rows x {sheet['max_column']} columns, "
            f"{len(sheet['merged_ranges'])} merged, {sheet['hyperlinks']} hyperlinks)"
        )
    props = info["properties"]
    shown = {k: v for k, v in props.items() if v not in (None, "", {}, [])}
    if shown:
        print("Properties:")
        for key, value in shown.items():
            print(f"  {key}: {value}")
    if info["defined_names"]:
        print("Defined names:")
        for name, formula in info["defined_names"].items():
            print(f"  {name}: {formula}")
    print(f"VBA project: {'yes' if info['has_vba'] else 'no'}")
    return 0


def _cmd_convert(args: argparse.Namespace) -> int:
    copy_workbook(
        args.source,
        args.target,
        data_only=args.data_only,
        preserve_styles=not args.no_styles,
        preserve_formulas=not args.data_only,
    )
    print(f"Wrote {args.target}")
    return 0


def _csv_value(value: Any) -> Any:
    if value is None:
        return ""
    if isinstance(value, bool):
        return value
    if isinstance(value, float) and value.is_integer() and abs(value) < 1e15:
        # Excel stores every number as a double; render whole numbers cleanly.
        return int(value)
    if isinstance(value, (dt.datetime, dt.date, dt.time)):
        return value.isoformat()
    if isinstance(value, dt.timedelta):
        return str(value)
    return value


def _cmd_export_csv(args: argparse.Namespace) -> int:
    workbook = load_workbook(args.workbook, read_only=True, data_only=not args.formulas)
    try:
        name = _select_sheet_name(workbook, args.sheet)
        sheet = workbook[name]
        delimiter = args.delimiter
        if len(delimiter) != 1:
            raise ValueError("delimiter must be a single character")
        with open(args.output, "w", encoding=args.encoding, newline="") as handle:
            writer = csv.writer(handle, delimiter=delimiter)
            count = 0
            for row in sheet.iter_rows(values_only=True):
                writer.writerow([_csv_value(value) for value in row])
                count += 1
        print(f"Exported {count} rows from {name!r} to {args.output}")
        return 0
    finally:
        workbook.close()


def _infer_csv_value(text: str) -> Any:
    if text == "":
        return None
    if text.strip() != text:
        return text
    if _INT_RE.match(text):
        try:
            value = int(text)
        except ValueError:
            return text
        # Avoid integers that would lose precision when stored as an Excel double.
        if abs(value) <= 9_007_199_254_740_991:
            return value
        return text
    if _FLOAT_RE.match(text):
        try:
            return float(text)
        except ValueError:
            return text
    upper = text.upper()
    if upper == "TRUE":
        return True
    if upper == "FALSE":
        return False
    return text


def _cmd_import_csv(args: argparse.Namespace) -> int:
    delimiter = args.delimiter
    if len(delimiter) != 1:
        raise ValueError("delimiter must be a single character")
    workbook = Workbook(write_only=True)
    sheet = workbook.add_worksheet(args.sheet)

    def rows() -> Any:
        with open(args.input, "r", encoding=args.encoding, newline="") as handle:
            reader = csv.reader(handle, delimiter=delimiter)
            first_row = True
            for raw_row in reader:
                if first_row and not args.no_header:
                    yield raw_row
                else:
                    yield [_infer_csv_value(cell) for cell in raw_row]
                first_row = False

    count = sheet.append_rows(rows())
    workbook.save(args.output)
    print(f"Imported {count} rows into {args.sheet!r} -> {args.output}")
    return 0


def _ensure_utf8_stdio() -> None:
    """Make CLI output robust on terminals whose default encoding is not UTF-8."""
    for stream in (sys.stdout, sys.stderr):
        reconfigure = getattr(stream, "reconfigure", None)
        if callable(reconfigure):
            try:
                reconfigure(encoding="utf-8", errors="replace")
            except (OSError, ValueError):  # pragma: no cover - unusual embedded streams
                pass


def main(argv: Sequence[str] | None = None) -> int:
    _ensure_utf8_stdio()
    parser = _build_parser()
    args = parser.parse_args(argv)
    handlers = {
        "info": _cmd_info,
        "convert": _cmd_convert,
        "export-csv": _cmd_export_csv,
        "import-csv": _cmd_import_csv,
    }
    try:
        return handlers[args.command](args)
    except (OSError, ValueError, KeyError, IndexError, RuntimeError, TypeError) as exc:
        print(f"ropenpyxl: error: {exc}", file=sys.stderr)
        return 2


if __name__ == "__main__":  # pragma: no cover
    raise SystemExit(main())
