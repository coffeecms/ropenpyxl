"""Worksheet implementations: editable, read-only-friendly and write-only."""

from __future__ import annotations

import os
from collections.abc import Iterable, Iterator, Mapping
from typing import Any

from .cell import Cell, parse_coordinate_arg
from .styles import (
    Color,
    Format,
    StyleBundle,
    coerce_format_spec,
    is_default_spec,
    spec_key,
    style_from_spec,
)
from .utils import (
    MAX_COL,
    MAX_ROW,
    cell_name,
    column_index_from_string,
    coordinate_to_tuple,
    get_column_letter,
    parse_range,
    range_to_string,
    xl_range,
)

__all__ = [
    "CellRange",
    "Worksheet",
    "WriteOnlyWorksheet",
]

_UNSET = object()
_VALID_STATES = {"visible", "hidden", "veryHidden"}


def _normalize_state(state: str) -> str:
    aliases = {
        "visible": "visible",
        "hidden": "hidden",
        "veryhidden": "veryHidden",
        "very_hidden": "veryHidden",
        "very hidden": "veryHidden",
    }
    key = str(state).strip().lower()
    if key not in aliases:
        raise ValueError("sheet_state must be 'visible', 'hidden' or 'veryHidden'")
    return aliases[key]


def _canonical_range(coord: str) -> tuple[str, tuple[int, int, int, int]]:
    bounds = parse_range(coord)
    return range_to_string(*bounds), bounds


def _resolve_bounds(
    sheet_max_row: int,
    sheet_max_col: int,
    min_row: int | None,
    max_row: int | None,
    min_col: int | None,
    max_col: int | None,
) -> tuple[int, int, int, int] | None:
    """Resolve openpyxl-style iteration bounds against a sheet's dimensions."""
    min_r = 1 if min_row is None else int(min_row)
    min_c = 1 if min_col is None else int(min_col)
    max_r = sheet_max_row if max_row is None else int(max_row)
    max_c = sheet_max_col if max_col is None else int(max_col)
    if min_r < 1 or min_c < 1:
        raise ValueError("min_row and min_col are one-based and must be >= 1")
    if max_r < min_r or max_c < min_c:
        return None
    return min_r, max_r, min_c, max_c


def _zero_based_bounds(first_row: int, first_col: int, last_row: int, last_col: int) -> tuple[int, int, int, int]:
    for name, value in (
        ("first_row", first_row),
        ("first_col", first_col),
        ("last_row", last_row),
        ("last_col", last_col),
    ):
        if isinstance(value, bool) or not isinstance(value, int):
            raise TypeError(f"{name} must be an integer")
        if value < 0:
            raise ValueError(f"{name} must be >= 0")
    if first_row > last_row or first_col > last_col:
        raise ValueError("range start must not be after range end")
    if last_row >= MAX_ROW or last_col >= MAX_COL:
        raise ValueError("range exceeds Excel worksheet limits")
    return first_row, first_col, last_row, last_col


class CellRange:
    """A parsed A1 range, mirroring openpyxl's ``CellRange`` basics."""

    __slots__ = ("coord", "min_row", "min_col", "max_row", "max_col")

    def __init__(self, coord: str) -> None:
        self.coord = range_to_string(*parse_range(coord))
        self.min_row, self.min_col, self.max_row, self.max_col = parse_range(self.coord)

    @property
    def bounds(self) -> tuple[int, int, int, int]:
        return self.min_row, self.min_col, self.max_row, self.max_col

    @property
    def min_column(self) -> int:
        return self.min_col

    @property
    def max_column(self) -> int:
        return self.max_col

    def __iter__(self) -> Iterator[tuple[int, int]]:
        for row in range(self.min_row, self.max_row + 1):
            for col in range(self.min_col, self.max_col + 1):
                yield row, col

    def __str__(self) -> str:
        return self.coord

    def __repr__(self) -> str:
        return f"CellRange({self.coord!r})"

    def __eq__(self, other: object) -> bool:
        if isinstance(other, CellRange):
            return self.coord == other.coord
        if isinstance(other, str):
            return self.coord == range_to_string(*parse_range(other))
        return NotImplemented

    def __hash__(self) -> int:
        return hash(self.coord)


class _MergedCellRangeCollection:
    def __init__(self, worksheet: "Worksheet") -> None:
        self._worksheet = worksheet

    @property
    def ranges(self) -> list[CellRange]:
        return [CellRange(coord) for coord in self._worksheet._merges]

    def add(self, coord: str) -> None:
        self._worksheet._add_merge(coord)

    def remove(self, coord: str) -> None:
        self._worksheet._remove_merge(coord)

    def discard(self, coord: str) -> None:
        key, _ = _canonical_range(coord)
        if key in self._worksheet._merges:
            self._worksheet._remove_merge(coord)

    def __iter__(self) -> Iterator[CellRange]:
        return iter(self.ranges)

    def __len__(self) -> int:
        return len(self._worksheet._merges)

    def __contains__(self, coord: object) -> bool:
        if not isinstance(coord, str):
            return False
        try:
            key, _ = _canonical_range(coord)
        except ValueError:
            return False
        return key in self._worksheet._merges

    def __repr__(self) -> str:
        return f"MergedCellRangeCollection({list(self._worksheet._merges)!r})"


class _ColumnDimension:
    __slots__ = ("_worksheet", "_index", "_width", "hidden", "bestFit", "style")

    def __init__(self, worksheet: "Worksheet", index: int) -> None:
        self._worksheet = worksheet
        self._index = index
        self._width: float | None = None
        self.hidden = False
        self.bestFit = False
        self.style: Any = None

    @property
    def width(self) -> float | None:
        return self._width

    @width.setter
    def width(self, value: float | None) -> None:
        if value is None:
            self._width = None
            return
        numeric = float(value)
        if numeric < 0 or numeric > 255:
            raise ValueError("column width must be between 0 and 255")
        self._width = numeric

    def __repr__(self) -> str:
        return f"ColumnDimension(width={self._width!r}, hidden={self.hidden!r})"


class _ColumnDimensionMapping:
    def __init__(self, worksheet: "Worksheet") -> None:
        self._worksheet = worksheet
        self._dims: dict[int, _ColumnDimension] = worksheet._col_dims

    def _resolve(self, key: Any) -> int:
        if isinstance(key, str):
            return column_index_from_string(key) - 1
        if isinstance(key, int) and not isinstance(key, bool):
            if key < 1:
                raise ValueError("column index is one-based")
            return key - 1
        raise TypeError("column key must be a letter or a one-based integer")

    def __getitem__(self, key: Any) -> _ColumnDimension:
        index = self._resolve(key)
        dim = self._dims.get(index)
        if dim is None:
            dim = _ColumnDimension(self._worksheet, index)
            self._dims[index] = dim
        return dim

    def __iter__(self) -> Iterator[str]:
        return (get_column_letter(index + 1) for index in sorted(self._worksheet._col_dims))

    def __len__(self) -> int:
        return len(self._worksheet._col_dims)

    def __contains__(self, key: object) -> bool:
        try:
            index = self._resolve(key)
        except (TypeError, ValueError):
            return False
        return index in self._worksheet._col_dims

    def get(self, key: Any, default: Any = None) -> Any:
        try:
            index = self._resolve(key)
        except (TypeError, ValueError):
            return default
        return self._worksheet._col_dims.get(index, default)


class _RowDimension:
    __slots__ = ("_worksheet", "_index", "_height", "hidden", "s")

    def __init__(self, worksheet: "Worksheet", index: int) -> None:
        self._worksheet = worksheet
        self._index = index
        self._height: float | None = None
        self.hidden = False
        self.s: Any = None

    @property
    def height(self) -> float | None:
        return self._height

    @height.setter
    def height(self, value: float | None) -> None:
        if value is None:
            self._height = None
            return
        numeric = float(value)
        if numeric < 0 or numeric > 409:
            raise ValueError("row height must be between 0 and 409 points")
        self._height = numeric

    def __repr__(self) -> str:
        return f"RowDimension(height={self._height!r}, hidden={self.hidden!r})"


class _RowDimensionMapping:
    def __init__(self, worksheet: "Worksheet") -> None:
        self._worksheet = worksheet
        self._dims: dict[int, _RowDimension] = worksheet._row_dims

    def _resolve(self, key: Any) -> int:
        if isinstance(key, bool) or not isinstance(key, int):
            raise TypeError("row key must be a one-based integer")
        if key < 1:
            raise ValueError("row index is one-based")
        return key - 1

    def __getitem__(self, key: Any) -> _RowDimension:
        index = self._resolve(key)
        dim = self._dims.get(index)
        if dim is None:
            dim = _RowDimension(self._worksheet, index)
            self._dims[index] = dim
        return dim

    def __iter__(self) -> Iterator[int]:
        return (index + 1 for index in sorted(self._worksheet._row_dims))

    def __len__(self) -> int:
        return len(self._worksheet._row_dims)

    def __contains__(self, key: object) -> bool:
        try:
            index = self._resolve(key)
        except (TypeError, ValueError):
            return False
        return index in self._worksheet._row_dims

    def get(self, key: Any, default: Any = None) -> Any:
        try:
            index = self._resolve(key)
        except (TypeError, ValueError):
            return default
        return self._worksheet._row_dims.get(index, default)


class _SheetView:
    def __init__(self, worksheet: Any) -> None:
        self._worksheet = worksheet

    @property
    def showGridLines(self) -> bool:  # noqa: N802 - openpyxl spelling
        value = self._worksheet._show_gridlines
        return True if value is None else bool(value)

    @showGridLines.setter
    def showGridLines(self, value: bool) -> None:  # noqa: N802
        self._worksheet._set_show_gridlines(bool(value))

    @property
    def zoomScale(self) -> int | None:  # noqa: N802
        return self._worksheet._zoom

    @zoomScale.setter
    def zoomScale(self, value: int) -> None:  # noqa: N802
        self._worksheet._set_zoom_value(int(value))


class _SheetProperties:
    def __init__(self, worksheet: Any) -> None:
        self._worksheet = worksheet

    @property
    def tabColor(self) -> Color | None:  # noqa: N802
        value = self._worksheet.tab_color
        if value is None:
            return None
        return Color(value)

    @tabColor.setter
    def tabColor(self, value: Any) -> None:  # noqa: N802
        self._worksheet.tab_color = value


class _FreezePaneAccessor:
    __slots__ = ("_worksheet",)

    def __init__(self, worksheet: Any) -> None:
        self._worksheet = worksheet

    def __call__(
        self,
        row: int,
        col: int = 0,
        top_row: int | None = None,
        left_col: int | None = None,
    ) -> None:
        self._worksheet._set_freeze_callable(row, col, top_row, left_col)

    @property
    def value(self) -> str | None:
        return self._worksheet._freeze_string()

    def __str__(self) -> str:
        return self._worksheet._freeze_string() or ""

    def __bool__(self) -> bool:
        return self._worksheet._freeze_string() is not None

    def __eq__(self, other: object) -> bool:
        if other is None or other == "":
            return self._worksheet._freeze_string() is None
        if isinstance(other, str):
            return self._worksheet._freeze_string() == other
        if isinstance(other, _FreezePaneAccessor):
            return self._worksheet._freeze_string() == other._worksheet._freeze_string()
        return NotImplemented

    def __repr__(self) -> str:
        return f"FreezePanes({self._worksheet._freeze_string()!r})"


class _FreezePanesDescriptor:
    def __get__(self, obj: Any, owner: Any = None) -> Any:
        if obj is None:
            return self
        return _FreezePaneAccessor(obj)

    def __set__(self, obj: Any, value: Any) -> None:
        obj._set_freeze_from_value(value)


class _AutoFilter:
    def __init__(self, worksheet: Any) -> None:
        self._worksheet = worksheet

    @property
    def ref(self) -> str | None:
        return self._worksheet._auto_filter

    @ref.setter
    def ref(self, value: str | None) -> None:
        self._worksheet._set_autofilter_ref(value)

    def __repr__(self) -> str:
        return f"AutoFilter(ref={self._worksheet._auto_filter!r})"


class _Hyperlink:
    __slots__ = ("target", "location", "display", "tooltip", "ref")

    def __init__(self, ref: str, target: str | None, location: str | None, display: str | None, tooltip: str | None) -> None:
        self.ref = ref
        self.target = target
        self.location = location
        self.display = display
        self.tooltip = tooltip

    def __repr__(self) -> str:
        return f"Hyperlink(ref={self.ref!r}, target={self.target!r})"


# ---------------------------------------------------------------------------
# Editable Worksheet
# ---------------------------------------------------------------------------


class Worksheet:
    """An editable worksheet supporting openpyxl and xlsxwriter idioms."""

    freeze_panes = _FreezePanesDescriptor()

    def __init__(
        self,
        parent: Any,
        title: str,
        *,
        _from_reader: Any = None,
        _orig_name: str | None = None,
        _data_only: bool = False,
        _sheet_state: str = "visible",
    ) -> None:
        self._parent = parent
        self._title = title
        self._from_reader = _from_reader
        self._orig_name = _orig_name
        self._data_only = _data_only
        self._sheet_state = _normalize_state(_sheet_state)

        self._cells: dict[tuple[int, int], Cell] = {}
        self._dirty_coords: set[tuple[int, int]] = set()

        self._merges: dict[str, tuple[int, int, int, int]] = {}
        self._merges_dirty = False
        self._original_merges: set[str] = set()

        self._col_dims: dict[int, _ColumnDimension] = {}
        self._row_dims: dict[int, _RowDimension] = {}
        self._col_formats: dict[int, dict[str, Any]] = {}
        self._row_formats: dict[int, dict[str, Any]] = {}

        self._freeze: tuple[int, int] | None = None
        self._freeze_top: tuple[int, int] | None = None
        self._auto_filter: str | None = None
        self._tab_color: str | None = None
        self._zoom: int | None = None
        self._show_gridlines: bool | None = None
        self._right_to_left = False
        self._new_hyperlinks: dict[tuple[int, int], tuple[str, str | None, str | None]] = {}
        self._images: list[tuple[int, int, str, float, float, int, int]] = []
        self._default_row_height: float | None = None

        self.column_dimensions = _ColumnDimensionMapping(self)
        self.row_dimensions = _RowDimensionMapping(self)
        self.sheet_view = _SheetView(self)
        self.sheet_properties = _SheetProperties(self)
        self.auto_filter = _AutoFilter(self)
        self.merged_cells = _MergedCellRangeCollection(self)

        self._max_row = 0
        self._max_col = 0
        if self._from_reader is not None:
            self._load_reader_metadata()

    # ----- reader metadata --------------------------------------------------

    def _load_reader_metadata(self) -> None:
        reader = self._from_reader
        min_r, min_c, max_r, max_c = reader.sheet_bounds(self._orig_name)
        if max_r >= 0:
            self._max_row = max_r + 1
            self._max_col = max_c + 1
        for r1, c1, r2, c2 in reader.merged_ranges(self._orig_name):
            coord = range_to_string(r1 + 1, c1 + 1, r2 + 1, c2 + 1)
            self._merges[coord] = (r1 + 1, c1 + 1, r2 + 1, c2 + 1)
        self._original_merges = set(self._merges)

    def _mark_cell_dirty(self, row: int, col: int) -> None:
        self._dirty_coords.add((row, col))

    def _load_cell_into(self, cell: Cell) -> None:
        row, col = cell._row, cell._column
        if self._from_reader is not None:
            cell._value = self._from_reader.get_cell(
                self._orig_name, row, col, self._data_only
            )
            spec = self._from_reader.get_style(self._orig_name, row, col)
            cell._style = style_from_spec(spec)
        else:
            cell._value = None
            cell._style = StyleBundle()
        cell._loaded = True

    # ----- identity ---------------------------------------------------------

    @property
    def title(self) -> str:
        return self._title

    @title.setter
    def title(self, value: str) -> None:
        self._parent._rename_sheet(self, value)

    @property
    def name(self) -> str:
        return self._title

    @name.setter
    def name(self, value: str) -> None:
        self._parent._rename_sheet(self, value)

    @property
    def sheet_state(self) -> str:
        return self._sheet_state

    @sheet_state.setter
    def sheet_state(self, value: str) -> None:
        self._sheet_state = _normalize_state(value)

    # ----- dimensions -------------------------------------------------------

    @property
    def max_row(self) -> int:
        return self._max_row

    @property
    def max_column(self) -> int:
        return self._max_col

    @property
    def min_row(self) -> int:
        return 1

    @property
    def min_column(self) -> int:
        return 1

    def calculate_dimension(self, force: bool = False) -> str:
        del force
        if self._max_row < 1 or self._max_col < 1:
            return "A1:A1"
        return range_to_string(1, 1, self._max_row, self._max_col)

    @property
    def dimensions(self) -> str:
        return self.calculate_dimension()

    def _update_dimensions(self, row: int, col: int) -> None:
        if row > self._max_row:
            self._max_row = row
        if col > self._max_col:
            self._max_col = col

    def _get_or_create_cell(self, row: int, col: int) -> Cell:
        if row < 1 or col < 1:
            raise ValueError("row and column are one-based and must be >= 1")
        if row > MAX_ROW or col > MAX_COL:
            raise ValueError("cell coordinate exceeds Excel worksheet limits")
        key = (row, col)
        cell = self._cells.get(key)
        if cell is None:
            cell = Cell(self, row, col)
            self._cells[key] = cell
        self._update_dimensions(row, col)
        return cell

    # ----- cell access ------------------------------------------------------

    def cell(self, row: Any, column: Any = None, value: Any = _UNSET) -> Cell:
        row_num, col_num = parse_coordinate_arg(row, column)
        cell = self._get_or_create_cell(row_num, col_num)
        if value is not _UNSET:
            cell.value = value
        return cell

    def __getitem__(self, key: str) -> Any:
        if not isinstance(key, str):
            raise TypeError("worksheet indices must be cell references or ranges")
        if ":" in key:
            min_row, min_col, max_row, max_col = parse_range(key)
            return tuple(
                tuple(self._get_or_create_cell(row, col) for col in range(min_col, max_col + 1))
                for row in range(min_row, max_row + 1)
            )
        row, col = coordinate_to_tuple(key)
        return self._get_or_create_cell(row, col)

    def __setitem__(self, key: str, value: Any) -> None:
        if not isinstance(key, str) or ":" in key:
            raise ValueError("only single cell coordinates can be assigned")
        row, col = coordinate_to_tuple(key)
        self._get_or_create_cell(row, col).value = value

    def __delitem__(self, key: str) -> None:
        """Reset a cell's value and style to an empty default cell."""
        if not isinstance(key, str) or ":" in key:
            raise ValueError("only single cell coordinates can be deleted")
        row, col = coordinate_to_tuple(key)
        cell = self._get_or_create_cell(row, col)
        cell._ensure_loaded()
        cell._value = None
        cell._as_string = False
        cell._cached_result = None
        cell._style = StyleBundle()
        cell._mark_dirty()

    def clear_cell(self, row: int, column: int) -> None:
        """Clear a cell's value and style (one-based coordinates)."""
        if row < 1 or column < 1:
            raise ValueError("row and column are one-based and must be >= 1")
        key = f"{get_column_letter(column)}{row}"
        self.__delitem__(key)

    def __iter__(self) -> Iterator[tuple[Cell, ...]]:
        return self.iter_rows()

    def __contains__(self, key: object) -> bool:
        if isinstance(key, str):
            try:
                row, col = coordinate_to_tuple(key)
            except ValueError:
                return False
            return (row, col) in self._cells or (
                self._from_reader is not None
                and row <= self._max_row
                and col <= self._max_col
                and self._native_value_or_none(row, col) is not None
            )
        return False

    def _native_value_or_none(self, row: int, col: int) -> Any:
        if self._from_reader is None:
            return None
        return self._from_reader.get_cell(self._orig_name, row, col, self._data_only)

    def _resolve_iter_bounds(
        self,
        min_row: int | None,
        max_row: int | None,
        min_col: int | None,
        max_col: int | None,
    ) -> tuple[int, int, int, int] | None:
        return _resolve_bounds(
            self._max_row, self._max_col, min_row, max_row, min_col, max_col
        )

    def iter_rows(
        self,
        min_row: int | None = None,
        max_row: int | None = None,
        min_col: int | None = None,
        max_col: int | None = None,
        values_only: bool = False,
    ) -> Iterator[Any]:
        bounds = self._resolve_iter_bounds(min_row, max_row, min_col, max_col)
        if bounds is None:
            return iter(())
        min_r, max_r, min_c, max_c = bounds
        if (
            values_only
            and self._from_reader is not None
            and not self._dirty_coords
        ):
            return self._from_reader.iter_rows(
                self._orig_name, min_r, max_r, min_c, max_c, self._data_only
            )
        return self._iter_rows_generator(min_r, max_r, min_c, max_c, values_only)

    def _iter_rows_generator(
        self, min_r: int, max_r: int, min_c: int, max_c: int, values_only: bool
    ) -> Iterator[Any]:
        for row in range(min_r, max_r + 1):
            values: list[Any] = []
            for col in range(min_c, max_c + 1):
                cell = self._cells.get((row, col))
                if cell is not None:
                    cell._ensure_loaded()
                    if values_only:
                        values.append(cell._value)
                    else:
                        values.append(cell)
                elif self._from_reader is not None:
                    if values_only:
                        values.append(
                            self._from_reader.get_cell(
                                self._orig_name, row, col, self._data_only
                            )
                        )
                    else:
                        values.append(self._get_or_create_cell(row, col))
                else:
                    values.append(None if values_only else self._get_or_create_cell(row, col))
            yield tuple(values)

    def _iter_value_at(self, row: int, col: int, values_only: bool) -> Any:
        cell = self._cells.get((row, col))
        if cell is not None:
            cell._ensure_loaded()
            return cell._value if values_only else cell
        if values_only:
            if self._from_reader is not None:
                return self._from_reader.get_cell(self._orig_name, row, col, self._data_only)
            return None
        return self._get_or_create_cell(row, col)

    def iter_cols(
        self,
        min_row: int | None = None,
        max_row: int | None = None,
        min_col: int | None = None,
        max_col: int | None = None,
        values_only: bool = False,
    ) -> Iterator[Any]:
        bounds = self._resolve_iter_bounds(min_row, max_row, min_col, max_col)
        if bounds is None:
            return iter(())
        min_r, max_r, min_c, max_c = bounds

        def _generate() -> Iterator[tuple[Any, ...]]:
            for col in range(min_c, max_c + 1):
                yield tuple(
                    self._iter_value_at(row, col, values_only)
                    for row in range(min_r, max_r + 1)
                )

        return _generate()

    @property
    def values(self) -> Iterator[tuple[Any, ...]]:
        return self.iter_rows(values_only=True)

    # ----- append -----------------------------------------------------------

    def append(self, iterable: Any, format: Any = None) -> None:
        fmt_spec = coerce_format_spec(format)
        if isinstance(iterable, Mapping):
            headers: dict[Any, int] = {}
            if self._max_row >= 1 and self._max_col >= 1:
                for col in range(1, self._max_col + 1):
                    header_cell = self._cells.get((1, col))
                    if header_cell is not None:
                        header_cell._ensure_loaded()
                        header_value = header_cell._value
                    else:
                        header_value = self._native_value_or_none(1, col)
                    if header_value is not None:
                        headers[header_value] = col
            if not headers:
                raise ValueError("cannot append a mapping without a header row")
            # Validate every key before mutating the sheet so a bad mapping
            # never leaves a partially written row behind.
            unknown = [key for key in iterable if key not in headers]
            if unknown:
                raise KeyError(f"unknown column header: {unknown[0]!r}")
            target_row = self._max_row + 1
            for key, value in iterable.items():
                cell = self._get_or_create_cell(target_row, headers[key])
                if fmt_spec is not None:
                    cell._apply_style_spec(fmt_spec)
                cell.value = value
            return
        target_row = self._max_row + 1
        col = 1
        for value in iterable:
            cell = self._get_or_create_cell(target_row, col)
            if fmt_spec is not None:
                cell._apply_style_spec(fmt_spec)
            cell.value = value
            col += 1

    def append_rows(self, rows: Iterable[Iterable[Any]], format: Any = None) -> int:
        count = 0
        for row in rows:
            self.append(row, format=format)
            count += 1
        return count

    # ----- xlsxwriter-style zero-based writers ------------------------------

    def _apply_format(self, cell: Cell, fmt: Any) -> None:
        if fmt is None:
            return
        spec = coerce_format_spec(fmt)
        if spec is not None:
            cell._apply_style_spec(spec)

    def write(self, row: int, col: int, value: Any, format: Any = None) -> Cell:
        cell = self._get_or_create_cell(row + 1, col + 1)
        self._apply_format(cell, format)
        cell.value = value
        return cell

    def write_row(self, row: int, col: int, data: Iterable[Any], format: Any = None) -> int:
        written = 0
        for offset, value in enumerate(data):
            self.write(row, col + offset, value, format)
            written += 1
        return written

    def write_column(self, row: int, col: int, data: Iterable[Any], format: Any = None) -> int:
        written = 0
        for offset, value in enumerate(data):
            self.write(row + offset, col, value, format)
            written += 1
        return written

    def write_string(self, row: int, col: int, string: Any, format: Any = None) -> Cell:
        cell = self._get_or_create_cell(row + 1, col + 1)
        self._apply_format(cell, format)
        cell._set_literal_value(str(string))
        return cell

    def write_number(self, row: int, col: int, number: Any, format: Any = None) -> Cell:
        if isinstance(number, bool) or not isinstance(number, (int, float)):
            raise TypeError("write_number() requires an int or float")
        return self.write(row, col, number, format)

    def write_boolean(self, row: int, col: int, boolean: bool, format: Any = None) -> Cell:
        if not isinstance(boolean, bool):
            raise TypeError("write_boolean() requires a bool")
        return self.write(row, col, boolean, format)

    def write_formula(
        self, row: int, col: int, formula: str, format: Any = None, value: Any = None
    ) -> Cell:
        cell = self._get_or_create_cell(row + 1, col + 1)
        self._apply_format(cell, format)
        cell._set_formula(formula, cached_result=value)
        return cell

    def write_datetime(self, row: int, col: int, date: Any, format: Any = None) -> Cell:
        return self.write(row, col, date, format)

    def write_blank(self, row: int, col: int, blank: Any = None, format: Any = None) -> Cell:
        del blank
        cell = self._get_or_create_cell(row + 1, col + 1)
        if format is None:
            return cell
        self._apply_format(cell, format)
        cell._ensure_loaded()
        cell._value = None
        cell._as_string = False
        cell._mark_dirty()
        return cell

    def write_url(
        self,
        row: int,
        col: int,
        url: str,
        format: Any = None,
        string: str | None = None,
        tooltip: str | None = None,
    ) -> Cell:
        if not isinstance(url, str) or not url:
            raise ValueError("url must be a non-empty string")
        display = string if string is not None else (
            url[len("internal:"):] if url.startswith("internal:") else url
        )
        cell = self.write(row, col, display, format)
        self._new_hyperlinks[(row, col)] = (url, string, tooltip)
        return cell

    def insert_image(self, row: int, col: int, filename: Any, options: Mapping[str, Any] | None = None) -> None:
        path = os.fspath(filename)
        if not os.path.isfile(path):
            raise FileNotFoundError(path)
        self._register_image(row, col, path, options or {})

    def _register_image(self, row: int, col: int, path: str, options: Mapping[str, Any]) -> None:
        _zero_based_bounds(row, col, row, col)
        scale_w = float(options.get("x_scale", options.get("scale_width", 1.0)))
        scale_h = float(options.get("y_scale", options.get("scale_height", 1.0)))
        if scale_w <= 0 or scale_h <= 0:
            raise ValueError("image scale factors must be positive")
        off_x = int(options.get("x_offset", 0))
        off_y = int(options.get("y_offset", 0))
        if off_x < 0 or off_y < 0:
            raise ValueError("image offsets must be non-negative")
        self._images.append((row, col, path, scale_w, scale_h, off_x, off_y))
        self._update_dimensions(row + 1, col + 1)

    def merge_range(
        self,
        first_row: int,
        first_col: int,
        last_row: int,
        last_col: int,
        data: Any,
        format: Any = None,
    ) -> Cell:
        first_row, first_col, last_row, last_col = _zero_based_bounds(
            first_row, first_col, last_row, last_col
        )
        if first_row == last_row and first_col == last_col:
            raise ValueError("cannot merge a single cell")
        cell = self.write(first_row, first_col, data, format)
        self._add_merge_bounds(first_row + 1, first_col + 1, last_row + 1, last_col + 1)
        self._update_dimensions(last_row + 1, last_col + 1)
        return cell

    # ----- merges -----------------------------------------------------------

    def _add_merge_bounds(self, min_row: int, min_col: int, max_row: int, max_col: int) -> None:
        if min_row == max_row and min_col == max_col:
            raise ValueError("cannot merge a single cell")
        for key, (r1, c1, r2, c2) in self._merges.items():
            if not (max_row < r1 or min_row > r2 or max_col < c1 or min_col > c2):
                raise ValueError(f"merge range overlaps existing merge {key}")
        coord = range_to_string(min_row, min_col, max_row, max_col)
        self._merges[coord] = (min_row, min_col, max_row, max_col)
        self._merges_dirty = True

    def _add_merge(self, coord: str) -> None:
        key, bounds = _canonical_range(coord)
        if key in self._merges:
            return
        self._add_merge_bounds(*bounds)

    def _remove_merge(self, coord: str) -> None:
        key, _ = _canonical_range(coord)
        if key not in self._merges:
            raise KeyError(f"merge range {key!r} does not exist")
        del self._merges[key]
        self._merges_dirty = True

    def merge_cells(
        self,
        range_string: str | None = None,
        start_row: int | None = None,
        start_column: int | None = None,
        end_row: int | None = None,
        end_column: int | None = None,
    ) -> None:
        if range_string is not None:
            if any(v is not None for v in (start_row, start_column, end_row, end_column)):
                raise ValueError("use either a range string or start/end coordinates")
            self._add_merge(range_string)
            return
        if None in (start_row, start_column, end_row, end_column):
            raise ValueError("start_row, start_column, end_row and end_column are required")
        self._add_merge_bounds(int(start_row), int(start_column), int(end_row), int(end_column))

    def unmerge_cells(
        self,
        range_string: str | None = None,
        start_row: int | None = None,
        start_column: int | None = None,
        end_row: int | None = None,
        end_column: int | None = None,
    ) -> None:
        if range_string is not None:
            self._remove_merge(range_string)
            return
        if None in (start_row, start_column, end_row, end_column):
            raise ValueError("start_row, start_column, end_row and end_column are required")
        coord = range_to_string(
            int(start_row), int(start_column), int(end_row), int(end_column)  # type: ignore[arg-type]
        )
        self._remove_merge(coord)

    # ----- rows / columns / views ------------------------------------------

    def set_column(
        self,
        first_col: int,
        last_col: int,
        width: float | None = None,
        format: Any = None,
        options: Mapping[str, Any] | None = None,
    ) -> None:
        if first_col < 0 or last_col < first_col or last_col >= MAX_COL:
            raise ValueError("column range is outside Excel limits")
        fmt_spec = coerce_format_spec(format)
        hidden = bool((options or {}).get("hidden", False))
        for col in range(first_col, last_col + 1):
            dim = self.column_dimensions[col + 1]
            if width is not None:
                dim.width = width
            if hidden:
                dim.hidden = True
            if fmt_spec is not None:
                self._col_formats[col] = fmt_spec

    def set_row(
        self,
        row: int,
        height: float | None = None,
        format: Any = None,
        options: Mapping[str, Any] | None = None,
    ) -> None:
        if row < 0 or row >= MAX_ROW:
            raise ValueError("row is outside Excel limits")
        dim = self.row_dimensions[row + 1]
        if height is not None:
            dim.height = height
        if (options or {}).get("hidden"):
            dim.hidden = True
        fmt_spec = coerce_format_spec(format)
        if fmt_spec is not None:
            self._row_formats[row] = fmt_spec

    def set_tab_color(self, color: Any) -> None:
        self.tab_color = color

    @property
    def tab_color(self) -> str | None:
        return self._tab_color

    @tab_color.setter
    def tab_color(self, value: Any) -> None:
        if value is None:
            self._tab_color = None
            return
        color = Color(value)
        self._tab_color = color.rgb

    def set_zoom(self, zoom: int = 100) -> None:
        if not 10 <= int(zoom) <= 400:
            raise ValueError("zoom must be between 10 and 400")
        self._zoom = int(zoom)

    def _set_zoom_value(self, zoom: int) -> None:
        self.set_zoom(zoom)

    def set_show_gridlines(self, visible: bool) -> None:
        self._show_gridlines = bool(visible)

    def _set_show_gridlines(self, visible: bool) -> None:
        self._show_gridlines = bool(visible)

    def hide_gridlines(self, option: int = 1) -> None:
        if option not in (0, 1, 2):
            raise ValueError("option must be 0, 1 or 2")
        self._show_gridlines = option == 0

    def set_right_to_left(self, enable: bool = True) -> None:
        self._right_to_left = bool(enable)

    def set_landscape(self) -> None:
        return None

    def set_portrait(self) -> None:
        return None

    def set_paper(self, paper_size: int = 9) -> None:
        del paper_size
        return None

    def set_margins(self, *args: Any, **kwargs: Any) -> None:
        del args, kwargs
        return None

    def set_header(self, *args: Any, **kwargs: Any) -> None:
        del args, kwargs
        return None

    def set_footer(self, *args: Any, **kwargs: Any) -> None:
        del args, kwargs
        return None

    def set_default_row(self, height: float | None = None, hide_unused_rows: bool = False) -> None:
        del hide_unused_rows
        if height is not None:
            numeric = float(height)
            if numeric < 0 or numeric > 409:
                raise ValueError("default row height must be between 0 and 409")
            self._parent._default_row_height = numeric

    # ----- freeze panes / autofilter ---------------------------------------

    def _set_freeze_from_value(self, value: Any) -> None:
        if value is None:
            self._freeze = None
            self._freeze_top = None
            return
        if isinstance(value, str):
            row, col = coordinate_to_tuple(value)
            if row == 1 and col == 1:
                self._freeze = None
                self._freeze_top = None
            else:
                self._freeze = (row - 1, col - 1)
                self._freeze_top = None
            return
        if isinstance(value, (tuple, list)) and len(value) == 2:
            self._set_freeze_callable(int(value[0]), int(value[1]))
            return
        raise TypeError("freeze_panes must be an A1 coordinate string, (row, col) or None")

    def _set_freeze_callable(
        self, row: int, col: int = 0, top_row: int | None = None, left_col: int | None = None
    ) -> None:
        if row < 0 or col < 0:
            raise ValueError("frozen row/column counts must be non-negative")
        if row == 0 and col == 0:
            self._freeze = None
            self._freeze_top = None
            return
        self._freeze = (int(row), int(col))
        if top_row is not None or left_col is not None:
            top = 0 if top_row is None else int(top_row)
            left = 0 if left_col is None else int(left_col)
            if top < 0 or left < 0:
                raise ValueError("top_row and left_col must be non-negative")
            self._freeze_top = (top, left)
        else:
            self._freeze_top = None

    def _freeze_string(self) -> str | None:
        if self._freeze_top is not None:
            return cell_name(*self._freeze_top)
        if self._freeze is not None:
            return cell_name(*self._freeze)
        return None

    def autofilter(self, first_row: int, first_col: int, last_row: int, last_col: int) -> None:
        first_row, first_col, last_row, last_col = _zero_based_bounds(
            first_row, first_col, last_row, last_col
        )
        self._auto_filter = xl_range(first_row, last_row, first_col, last_col)

    def _set_autofilter_ref(self, value: str | None) -> None:
        if value is None:
            self._auto_filter = None
            return
        if not isinstance(value, str):
            raise TypeError("auto_filter.ref must be a range string or None")
        self._auto_filter = range_to_string(*parse_range(value))

    # ----- sheet activation / visibility -----------------------------------

    def activate(self) -> None:
        self._parent._set_active_sheet(self)

    def select(self) -> None:
        return None

    def hide(self) -> None:
        self.sheet_state = "hidden"

    def very_hidden(self) -> None:
        self.sheet_state = "veryHidden"

    def __repr__(self) -> str:
        return f"<Worksheet {self._title!r}>"


# ---------------------------------------------------------------------------
# Write-only streaming Worksheet
# ---------------------------------------------------------------------------


class WriteOnlyWorksheet:
    """A worksheet backed directly by the native streaming writer.

    Cells are written immediately and cannot be read back.  This is the
    fastest write path and keeps memory flat in ``low_memory`` and
    ``constant_memory`` modes.
    """

    freeze_panes = _FreezePanesDescriptor()

    def __init__(self, book: Any, index: int, title: str) -> None:
        self._book = book
        self._native = book._native
        self._index = index
        self._title = title
        self._sheet_state = "visible"
        self._max_row = 0
        self._max_col = 0
        self._append_cursor = 0
        self._freeze: tuple[int, int] | None = None
        self._freeze_top: tuple[int, int] | None = None
        self._auto_filter: str | None = None
        self._tab_color: str | None = None
        self._zoom: int | None = None
        self._show_gridlines: bool | None = None
        self._right_to_left = False
        self.sheet_view = _SheetView(self)
        self.sheet_properties = _SheetProperties(self)
        self.auto_filter = _AutoFilter(self)

    def _check_open(self) -> None:
        self._book._check_open()

    @property
    def title(self) -> str:
        return self._title

    @title.setter
    def title(self, value: str) -> None:
        self._check_open()
        self._book._rename_sheet(self, value)
        self._title = value

    @property
    def name(self) -> str:
        return self._title

    @name.setter
    def name(self, value: str) -> None:
        self.title = value

    @property
    def sheet_state(self) -> str:
        return self._sheet_state

    @sheet_state.setter
    def sheet_state(self, value: str) -> None:
        self._check_open()
        state = _normalize_state(value)
        self._native.set_sheet_state(self._index, state)
        self._sheet_state = state

    @property
    def max_row(self) -> int:
        return self._max_row

    @property
    def max_column(self) -> int:
        return self._max_col

    @property
    def index(self) -> int:
        return self._index

    def _format_id(self, fmt: Any) -> int | None:
        if fmt is None:
            return None
        return self._book._format_id(fmt)

    def _note_cell(self, row: int, col: int) -> None:
        if row + 1 > self._max_row:
            self._max_row = row + 1
        if row + 1 > self._append_cursor:
            self._append_cursor = row + 1
        if col + 1 > self._max_col:
            self._max_col = col + 1

    def _note_row(self, row: int) -> None:
        if row + 1 > self._max_row:
            self._max_row = row + 1

    # ----- reading is intentionally unsupported -----------------------------

    def __getitem__(self, key: Any) -> Any:
        raise NotImplementedError(
            "write-only worksheets cannot be read; use load_workbook(read_only=True)"
        )

    def cell(self, row: Any, column: Any = None, value: Any = _UNSET) -> None:
        if value is _UNSET:
            raise NotImplementedError(
                "write-only worksheets cannot read cells; pass value= to write immediately"
            )
        row_num, col_num = parse_coordinate_arg(row, column)
        self._check_open()
        self._native.write_cell(self._index, row_num - 1, col_num - 1, value, None)
        self._note_cell(row_num - 1, col_num - 1)

    def __setitem__(self, key: str, value: Any) -> None:
        if not isinstance(key, str) or ":" in key:
            raise ValueError("only single cell coordinates can be assigned")
        row, col = coordinate_to_tuple(key)
        self._check_open()
        self._native.write_cell(self._index, row - 1, col - 1, value, None)
        self._note_cell(row - 1, col - 1)

    def iter_rows(self, *args: Any, **kwargs: Any) -> Any:
        del args, kwargs
        raise NotImplementedError("write-only worksheets cannot be iterated")

    iter_cols = iter_rows

    @property
    def values(self) -> Any:
        raise NotImplementedError("write-only worksheets do not expose cell values")

    # ----- xlsxwriter-style 0-based writers --------------------------------

    def write(self, row: int, col: int, value: Any, format: Any = None, strings_to_formulas: bool = True) -> None:
        self._check_open()
        _zero_based_bounds(row, col, row, col)
        self._native.write_cell(self._index, row, col, value, self._format_id(format))
        self._note_cell(row, col)

    def write_row(self, row: int, col: int, data: Iterable[Any], format: Any = None) -> int:
        self._check_open()
        _zero_based_bounds(row, col, row, col)
        written = self._native.write_row(
            self._index, row, col, data, self._format_id(format), True
        )
        self._note_row(row)
        if written:
            self._max_col = max(self._max_col, col + written)
            self._append_cursor = max(self._append_cursor, row + 1)
        return written

    def write_column(self, row: int, col: int, data: Iterable[Any], format: Any = None) -> int:
        self._check_open()
        _zero_based_bounds(row, col, row, col)
        written = self._native.write_column(
            self._index, row, col, data, self._format_id(format), True
        )
        if written:
            self._max_row = max(self._max_row, row + written)
            self._max_col = max(self._max_col, col + 1)
            self._append_cursor = max(self._append_cursor, row + written)
        return written

    def append(self, iterable: Iterable[Any], format: Any = None) -> None:
        self._check_open()
        row = self._append_cursor
        fmt_id = self._format_id(format)
        written = self._native.write_row(self._index, row, 0, iterable, fmt_id, True)
        self._append_cursor += 1
        self._note_row(row)
        if written:
            self._max_col = max(self._max_col, written)

    def append_rows(self, rows: Iterable[Iterable[Any]], format: Any = None) -> int:
        self._check_open()
        start_row = self._append_cursor
        fmt_id = self._format_id(format)
        count = self._native.write_rows(self._index, start_row, 0, rows, fmt_id, True)
        self._append_cursor += count
        self._max_row = max(self._max_row, start_row + count)
        return count

    def write_string(self, row: int, col: int, string: Any, format: Any = None) -> None:
        self._check_open()
        _zero_based_bounds(row, col, row, col)
        self._native.write_string(
            self._index, row, col, str(string), self._format_id(format)
        )
        self._note_cell(row, col)

    def write_number(self, row: int, col: int, number: Any, format: Any = None) -> None:
        if isinstance(number, bool) or not isinstance(number, (int, float)):
            raise TypeError("write_number() requires an int or float")
        self.write(row, col, number, format)

    def write_boolean(self, row: int, col: int, boolean: bool, format: Any = None) -> None:
        if not isinstance(boolean, bool):
            raise TypeError("write_boolean() requires a bool")
        self.write(row, col, boolean, format)

    def write_formula(
        self, row: int, col: int, formula: str, format: Any = None, value: Any = None
    ) -> None:
        self._check_open()
        _zero_based_bounds(row, col, row, col)
        result = None if value is None else str(value)
        self._native.write_formula(
            self._index, row, col, formula, result, self._format_id(format)
        )
        self._note_cell(row, col)

    def write_datetime(self, row: int, col: int, date: Any, format: Any = None) -> None:
        self.write(row, col, date, format)

    def write_blank(self, row: int, col: int, blank: Any = None, format: Any = None) -> None:
        del blank
        self._check_open()
        _zero_based_bounds(row, col, row, col)
        self._native.write_blank(self._index, row, col, self._format_id(format))
        self._note_cell(row, col)

    def write_url(
        self,
        row: int,
        col: int,
        url: str,
        format: Any = None,
        string: str | None = None,
        tooltip: str | None = None,
    ) -> None:
        self._check_open()
        _zero_based_bounds(row, col, row, col)
        if not isinstance(url, str) or not url:
            raise ValueError("url must be a non-empty string")
        self._native.write_url(
            self._index,
            row,
            col,
            url,
            string,
            tooltip,
            self._format_id(format),
        )
        self._note_cell(row, col)

    def insert_image(self, row: int, col: int, filename: Any, options: Mapping[str, Any] | None = None) -> None:
        self._check_open()
        path = os.fspath(filename)
        if not os.path.isfile(path):
            raise FileNotFoundError(path)
        opts = options or {}
        scale_w = float(opts.get("x_scale", opts.get("scale_width", 1.0)))
        scale_h = float(opts.get("y_scale", opts.get("scale_height", 1.0)))
        off_x = int(opts.get("x_offset", 0))
        off_y = int(opts.get("y_offset", 0))
        self._native.insert_image(
            self._index, row, col, path, scale_w, scale_h, off_x, off_y
        )
        self._note_cell(row, col)

    def merge_range(
        self,
        first_row: int,
        first_col: int,
        last_row: int,
        last_col: int,
        data: Any,
        format: Any = None,
    ) -> None:
        self._check_open()
        first_row, first_col, last_row, last_col = _zero_based_bounds(
            first_row, first_col, last_row, last_col
        )
        if first_row == last_row and first_col == last_col:
            raise ValueError("cannot merge a single cell")
        fmt_id = self._format_id(format)
        text = data if isinstance(data, str) else ""
        self._native.merge_range(
            self._index, first_row, first_col, last_row, last_col, text, fmt_id
        )
        if not isinstance(data, str) and data is not None:
            self._native.write_cell(self._index, first_row, first_col, data, fmt_id)
        self._note_cell(last_row, last_col)

    def merge_cells(self, range_string: str) -> None:
        min_row, min_col, max_row, max_col = parse_range(range_string)
        if min_row == max_row and min_col == max_col:
            raise ValueError("cannot merge a single cell")
        self._check_open()
        self._native.merge_range(
            self._index, min_row - 1, min_col - 1, max_row - 1, max_col - 1, "", None
        )
        self._note_cell(max_row - 1, max_col - 1)

    # ----- rows / columns / views ------------------------------------------

    def set_column(
        self,
        first_col: int,
        last_col: int,
        width: float | None = None,
        format: Any = None,
        options: Mapping[str, Any] | None = None,
    ) -> None:
        self._check_open()
        if first_col < 0 or last_col < first_col or last_col >= MAX_COL:
            raise ValueError("column range is outside Excel limits")
        hidden = bool((options or {}).get("hidden", False))
        self._native.set_column(
            self._index, first_col, last_col, width, self._format_id(format), hidden
        )
        if width is not None:
            self._max_col = max(self._max_col, 0)

    def set_row(
        self,
        row: int,
        height: float | None = None,
        format: Any = None,
        options: Mapping[str, Any] | None = None,
    ) -> None:
        self._check_open()
        if row < 0 or row >= MAX_ROW:
            raise ValueError("row is outside Excel limits")
        hidden = bool((options or {}).get("hidden", False))
        self._native.set_row(
            self._index, row, height, self._format_id(format), hidden
        )
        self._note_row(row)

    def set_default_row(self, height: float | None = None, hide_unused_rows: bool = False) -> None:
        del hide_unused_rows
        self._check_open()
        if height is None:
            return
        numeric = float(height)
        if numeric < 0 or numeric > 409:
            raise ValueError("default row height must be between 0 and 409")
        self._book._default_row_height = numeric

    def set_tab_color(self, color: Any) -> None:
        self._check_open()
        self.tab_color = color

    @property
    def tab_color(self) -> str | None:
        return self._tab_color

    @tab_color.setter
    def tab_color(self, value: Any) -> None:
        self._check_open()
        if value is None:
            self._tab_color = None
            return
        color = Color(value)
        self._native.set_tab_color(self._index, color.rgb or "FF000000")
        self._tab_color = color.rgb

    def set_zoom(self, zoom: int = 100) -> None:
        self._check_open()
        if not 10 <= int(zoom) <= 400:
            raise ValueError("zoom must be between 10 and 400")
        self._native.set_zoom(self._index, int(zoom))
        self._zoom = int(zoom)

    def _set_zoom_value(self, zoom: int) -> None:
        self.set_zoom(zoom)

    def _set_show_gridlines(self, visible: bool) -> None:
        self._check_open()
        self._native.set_gridlines(self._index, bool(visible))
        self._show_gridlines = bool(visible)

    def set_show_gridlines(self, visible: bool) -> None:
        self._set_show_gridlines(visible)

    def hide_gridlines(self, option: int = 1) -> None:
        if option not in (0, 1, 2):
            raise ValueError("option must be 0, 1 or 2")
        self._set_show_gridlines(option == 0)

    def set_right_to_left(self, enable: bool = True) -> None:
        self._check_open()
        self._native.set_right_to_left(self._index, bool(enable))
        self._right_to_left = bool(enable)

    # ----- freeze panes / autofilter ---------------------------------------

    def _set_freeze_from_value(self, value: Any) -> None:
        if value is None:
            self._freeze = None
            self._freeze_top = None
            return
        if isinstance(value, str):
            row, col = coordinate_to_tuple(value)
            if row == 1 and col == 1:
                self._freeze = None
                self._freeze_top = None
            else:
                self._freeze = (row - 1, col - 1)
                self._freeze_top = None
            return
        if isinstance(value, (tuple, list)) and len(value) == 2:
            self._set_freeze_callable(int(value[0]), int(value[1]))
            return
        raise TypeError("freeze_panes must be an A1 coordinate string, (row, col) or None")

    def _set_freeze_callable(
        self, row: int, col: int = 0, top_row: int | None = None, left_col: int | None = None
    ) -> None:
        self._check_open()
        if row < 0 or col < 0:
            raise ValueError("frozen row/column counts must be non-negative")
        if row == 0 and col == 0:
            self._freeze = None
            self._freeze_top = None
            return
        self._native.freeze_panes(self._index, int(row), int(col))
        self._freeze = (int(row), int(col))
        if top_row is not None or left_col is not None:
            top = 0 if top_row is None else int(top_row)
            left = 0 if left_col is None else int(left_col)
            self._native.freeze_panes_top_cell(self._index, top, left)
            self._freeze_top = (top, left)
        else:
            self._freeze_top = None

    def _freeze_string(self) -> str | None:
        if self._freeze_top is not None:
            return cell_name(*self._freeze_top)
        if self._freeze is not None:
            return cell_name(*self._freeze)
        return None

    def autofilter(self, first_row: int, first_col: int, last_row: int, last_col: int) -> None:
        self._check_open()
        first_row, first_col, last_row, last_col = _zero_based_bounds(
            first_row, first_col, last_row, last_col
        )
        self._native.autofilter(
            self._index, first_row, first_col, last_row, last_col
        )
        self._auto_filter = xl_range(first_row, last_row, first_col, last_col)

    def _set_autofilter_ref(self, value: str | None) -> None:
        self._check_open()
        if value is None:
            self._auto_filter = None
            return
        if not isinstance(value, str):
            raise TypeError("auto_filter.ref must be a range string or None")
        min_row, min_col, max_row, max_col = parse_range(value)
        self._native.autofilter(
            self._index, min_row - 1, min_col - 1, max_row - 1, max_col - 1
        )
        self._auto_filter = range_to_string(min_row, min_col, max_row, max_col)

    def activate(self) -> None:
        self._book._set_active_sheet(self)

    def select(self) -> None:
        return None

    def hide(self) -> None:
        self.sheet_state = "hidden"

    def very_hidden(self) -> None:
        self.sheet_state = "veryHidden"

    def __repr__(self) -> str:
        return f"<WriteOnlyWorksheet {self._title!r}>"
