"""Coordinate, range and color helpers shared across ropenpyxl.

The public helpers mirror the most frequently used utilities from
``openpyxl.utils`` and ``xlsxwriter.utility``.
"""

from __future__ import annotations

import re
from typing import Any, Iterator, Tuple

from . import _core

__all__ = [
    "ABS_MAX_COL",
    "ABS_MAX_ROW",
    "MAX_COL",
    "MAX_ROW",
    "cell_name",
    "column_index_from_string",
    "coordinate_from_string",
    "coordinate_to_tuple",
    "get_column_letter",
    "get_column_interval",
    "normalize_color",
    "parse_range",
    "quote_sheetname",
    "range_boundaries",
    "range_to_string",
    "xl_range",
    "xl_rows",
]

MAX_ROW = 1_048_576
MAX_COL = 16_384
ABS_MAX_ROW = MAX_ROW
ABS_MAX_COL = MAX_COL

_CELL_RE = re.compile(r"^\$?([A-Za-z]{1,3})\$?([1-9][0-9]*)$")
_COL_RE = re.compile(r"^\$?([A-Za-z]{1,3})$")

_NAMED_COLORS = {
    "black": "FF000000",
    "white": "FFFFFFFF",
    "red": "FFFF0000",
    "green": "FF008000",
    "lime": "FF00FF00",
    "blue": "FF0000FF",
    "yellow": "FFFFFF00",
    "cyan": "FF00FFFF",
    "aqua": "FF00FFFF",
    "magenta": "FFFF00FF",
    "fuchsia": "FFFF00FF",
    "gray": "FF808080",
    "grey": "FF808080",
    "silver": "FFC0C0C0",
    "maroon": "FF800000",
    "olive": "FF808000",
    "navy": "FF000080",
    "purple": "FF800080",
    "teal": "FF008080",
    "orange": "FFFFA500",
    "darkred": "FF8B0000",
    "darkgreen": "FF006400",
    "darkblue": "FF00008B",
    "lightgray": "FFD3D3D3",
    "lightgrey": "FFD3D3D3",
    "darkgray": "FFA9A9A9",
    "darkgrey": "FFA9A9A9",
}


def get_column_letter(col_idx: int) -> str:
    """Convert a one-based column index into letters (``1 -> 'A'``)."""
    if isinstance(col_idx, bool) or not isinstance(col_idx, int):
        raise TypeError("col_idx must be an integer")
    if col_idx < 1 or col_idx > MAX_COL:
        raise ValueError(f"col_idx must be between 1 and {MAX_COL}, got {col_idx}")
    return _core.column_letter(col_idx - 1)


def column_index_from_string(column: str) -> int:
    """Convert column letters into a one-based index (``'A' -> 1``)."""
    if not isinstance(column, str):
        raise TypeError("column must be a string")
    match = _COL_RE.match(column.strip())
    if not match:
        raise ValueError(f"invalid column name: {column!r}")
    letters = match.group(1).upper()
    index = 0
    for char in letters:
        index = index * 26 + (ord(char) - ord("A") + 1)
    if index > MAX_COL:
        raise ValueError(f"column {column!r} is outside Excel's limit of {MAX_COL} columns")
    return index


def coordinate_from_string(coordinate: str) -> Tuple[str, int]:
    """Split an A1 coordinate into ``(column_letters, row)``."""
    if not isinstance(coordinate, str):
        raise TypeError("coordinate must be a string")
    match = _CELL_RE.match(coordinate.strip())
    if not match:
        raise ValueError(f"invalid cell coordinate: {coordinate!r}")
    column = match.group(1).upper()
    row = int(match.group(2))
    col_index = column_index_from_string(column)
    if row < 1 or row > MAX_ROW:
        raise ValueError(f"row {row} is outside Excel's limit of {MAX_ROW} rows")
    return column, row


def coordinate_to_tuple(coordinate: str) -> Tuple[int, int]:
    """Convert an A1 coordinate into one-based ``(row, column)``."""
    column, row = coordinate_from_string(coordinate)
    return row, column_index_from_string(column)


def cell_name(row: int, col: int) -> str:
    """Convert zero-based ``(row, col)`` into an A1 coordinate."""
    if row < 0 or col < 0:
        raise ValueError("row and col must be non-negative")
    return _core.cell_name(int(row), int(col))


def range_to_string(min_row: int, min_col: int, max_row: int, max_col: int) -> str:
    """Convert one-based inclusive bounds into an A1 range string."""
    if min(min_row, min_col, max_row, max_col) < 1:
        raise ValueError("range bounds are one-based and must be >= 1")
    if min_row > max_row or min_col > max_col:
        raise ValueError("range start must not be after range end")
    return f"{get_column_letter(min_col)}{min_row}:{get_column_letter(max_col)}{max_row}"


def _split_range(range_string: str) -> Tuple[str, str]:
    if not isinstance(range_string, str):
        raise TypeError("range must be a string")
    text = range_string.strip()
    if "!" in text:
        text = text.rsplit("!", 1)[1]
    text = text.replace("$", "")
    if ":" in text:
        start, end = text.split(":", 1)
    else:
        start = end = text
    if not start or not end:
        raise ValueError(f"invalid range: {range_string!r}")
    return start, end


def parse_range(range_string: str) -> Tuple[int, int, int, int]:
    """Parse an A1 range into one-based inclusive ``(min_row, min_col, max_row, max_col)``."""
    start, end = _split_range(range_string)
    r1, c1 = coordinate_to_tuple(start)
    r2, c2 = coordinate_to_tuple(end)
    # Excel normalises reversed ranges, as openpyxl does.
    return min(r1, r2), min(c1, c2), max(r1, r2), max(c1, c2)


def range_boundaries(range_string: str) -> Tuple[int, int, int, int]:
    """openpyxl-compatible variant returning ``(min_col, min_row, max_col, max_row)``."""
    min_row, min_col, max_row, max_col = parse_range(range_string)
    return min_col, min_row, max_col, max_row


def get_column_interval(start: str | int, end: str | int) -> list[str]:
    """Return column letters from ``start`` through ``end`` inclusive."""
    start_idx = column_index_from_string(start) if isinstance(start, str) else int(start)
    end_idx = column_index_from_string(end) if isinstance(end, str) else int(end)
    if start_idx < 1 or end_idx > MAX_COL:
        raise ValueError("column index outside Excel limits")
    if start_idx > end_idx:
        return []
    return [get_column_letter(index) for index in range(start_idx, end_idx + 1)]


def xl_range(first_row: int, last_row: int, first_col: int, last_col: int) -> str:
    """xlsxwriter-style A1 range from zero-based inclusive row/column indices."""
    if min(first_row, last_row, first_col, last_col) < 0:
        raise ValueError("row and column indices must be non-negative")
    top, bottom = sorted((first_row, last_row))
    left, right = sorted((first_col, last_col))
    return (
        f"{get_column_letter(left + 1)}{top + 1}:"
        f"{get_column_letter(right + 1)}{bottom + 1}"
    )


def xl_rows(rows: int) -> str:
    """Return an absolute row range such as ``'$1:$10'``."""
    if rows <= 0 or rows > MAX_ROW:
        raise ValueError("rows must be between 1 and 1048576")
    return f"$1:${rows}"


def quote_sheetname(sheetname: str) -> str:
    """Quote a worksheet name for use in formulas when required."""
    if not isinstance(sheetname, str):
        raise TypeError("sheetname must be a string")
    if not sheetname:
        return "''"
    if re.match(r"^[A-Za-z_][A-Za-z0-9_.]*$", sheetname) and not re.match(
        r"^[A-Za-z]{1,3}[0-9]+$", sheetname
    ):
        return sheetname
    return "'" + sheetname.replace("'", "''") + "'"


def normalize_color(value: Any) -> str | None:
    """Normalise a color value into an eight digit ``AARRGGBB`` string.

    Accepts :class:`ropenpyxl.Color`, openpyxl-like objects exposing ``rgb``,
    ``#RRGGBB`` / ``RRGGBB`` / ``AARRGGBB`` strings, three digit hex shorthand
    and common CSS color names.  ``None`` and empty strings map to ``None``.
    """
    if value is None:
        return None
    if isinstance(value, str):
        text = value.strip()
        if not text:
            return None
        lowered = text.lower()
        if lowered in _NAMED_COLORS:
            return _NAMED_COLORS[lowered]
        if lowered.startswith("theme:") or lowered.startswith("indexed:"):
            raise ValueError(f"theme/indexed colors are not supported directly: {value!r}")
        hex_text = lowered.lstrip("#")
        if hex_text.startswith("0x"):
            hex_text = hex_text[2:]
        if len(hex_text) == 3:
            hex_text = "".join(ch * 2 for ch in hex_text)
        if len(hex_text) == 6:
            hex_text = "ff" + hex_text
        if len(hex_text) == 8 and all(ch in "0123456789abcdef" for ch in hex_text):
            return hex_text.upper()
        raise ValueError(f"invalid color value: {value!r}")
    rgb = getattr(value, "rgb", None)
    if rgb is not None:
        return normalize_color(rgb)
    raise TypeError(f"cannot interpret {type(value).__name__} as a color")


def iter_cell_coordinates(min_row: int, max_row: int, min_col: int, max_col: int) -> Iterator[Tuple[int, int]]:
    """Yield one-based coordinates row-major within inclusive bounds."""
    for row in range(min_row, max_row + 1):
        for col in range(min_col, max_col + 1):
            yield row, col
