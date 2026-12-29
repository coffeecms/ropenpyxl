"""Read-only workbook and worksheet objects backed directly by Rust."""

from __future__ import annotations

import datetime as _dt
import decimal
import os
from collections.abc import Iterator
from typing import Any

from . import _core
from .styles import StyleBundle, is_default_spec, spec_key, style_from_spec
from .utils import (
    MAX_COL,
    MAX_ROW,
    column_index_from_string,
    coordinate_from_string,
    coordinate_to_tuple,
    get_column_letter,
    parse_range,
    range_to_string,
    xl_range,
)
from .workbook import DefinedNameDict, DocumentProperties, Workbook
from .worksheet import CellRange, _Hyperlink, _resolve_bounds

__all__ = [
    "ReadOnlyCell",
    "ReadOnlyWorkbook",
    "ReadOnlyWorksheet",
    "load_workbook",
]


def _extract_source(source: Any) -> tuple[str | None, bytes | None, str]:
    if isinstance(source, (str, os.PathLike)):
        path = os.fspath(source)
        if not isinstance(path, str):
            path = os.fsdecode(path)
        if "\x00" in path:
            raise ValueError("workbook path contains a null byte")
        if not os.path.exists(path):
            raise FileNotFoundError(path)
        return path, None, path
    if isinstance(source, (bytes, bytearray, memoryview)):
        data = bytes(source)
        if not data:
            raise ValueError("workbook data is empty")
        return None, data, "<bytes>"
    reader = getattr(source, "read", None)
    if callable(reader):
        data = reader()
        if not isinstance(data, (bytes, bytearray, memoryview)):
            raise TypeError("file-like object must return bytes from read()")
        data = bytes(data)
        if not data:
            raise ValueError("workbook data is empty")
        return None, data, str(getattr(source, "name", "<file-like>"))
    raise TypeError(
        "filename must be a path, bytes, bytearray or a binary file-like object"
    )


def open_native_reader(source: Any) -> tuple[_core.NativeReader, str]:
    """Open a ``NativeReader`` from any supported source."""
    path, data, label = _extract_source(source)
    native = _core.NativeReader(path=path, data=data)
    return native, label


def _data_type(value: Any) -> str:
    if value is None:
        return "n"
    if isinstance(value, bool):
        return "b"
    if isinstance(value, (int, float, decimal.Decimal)):
        return "n"
    if isinstance(value, (_dt.datetime, _dt.date, _dt.time, _dt.timedelta)):
        return "d"
    if isinstance(value, str):
        if value.startswith("="):
            return "f"
        return "s"
    return "s"


class _ReadOnlyMergedCells:
    def __init__(self, worksheet: "ReadOnlyWorksheet", coords: list[str]) -> None:
        self._worksheet = worksheet
        self._coords = coords

    @property
    def ranges(self) -> list[CellRange]:
        return [CellRange(coord) for coord in self._coords]

    def __iter__(self) -> Iterator[CellRange]:
        return iter(self.ranges)

    def __len__(self) -> int:
        return len(self._coords)

    def __contains__(self, coord: object) -> bool:
        if not isinstance(coord, str):
            return False
        try:
            key = range_to_string(*parse_range(coord))
        except ValueError:
            return False
        return key in self._coords

    def add(self, coord: str) -> None:
        raise TypeError("read-only worksheet merges cannot be modified")

    def remove(self, coord: str) -> None:
        raise TypeError("read-only worksheet merges cannot be modified")

    def __repr__(self) -> str:
        return f"MergedCellRanges({self._coords!r})"


class ReadOnlyCell:
    """A cell on a :class:`ReadOnlyWorksheet`.  Values are immutable."""

    __slots__ = (
        "_worksheet",
        "_row",
        "_column",
        "_value",
        "_style",
        "_style_loaded",
        "_value_loaded",
    )

    def __init__(
        self,
        worksheet: "ReadOnlyWorksheet",
        row: int,
        column: int,
        value: Any = None,
        *,
        _loaded: bool = True,
    ) -> None:
        self._worksheet = worksheet
        self._row = row
        self._column = column
        self._value = value
        self._value_loaded = _loaded
        self._style: StyleBundle | None = None
        self._style_loaded = False

    @property
    def row(self) -> int:
        return self._row

    @property
    def column(self) -> int:
        return self._column

    @property
    def column_letter(self) -> str:
        return get_column_letter(self._column)

    @property
    def coordinate(self) -> str:
        return f"{self.column_letter}{self._row}"

    @property
    def parent(self) -> "ReadOnlyWorksheet":
        return self._worksheet

    @property
    def value(self) -> Any:
        if not self._value_loaded:
            self._value = self._worksheet._reader.get_cell(
                self._worksheet.title, self._row, self._column, self._worksheet._data_only
            )
            self._value_loaded = True
        return self._value

    @value.setter
    def value(self, new_value: Any) -> None:
        del new_value
        raise AttributeError("read-only cell values cannot be modified")

    @property
    def data_type(self) -> str:
        return _data_type(self.value)

    def _ensure_style(self) -> StyleBundle:
        if not self._style_loaded:
            spec = self._worksheet._reader.get_style(
                self._worksheet.title, self._row, self._column
            )
            self._style = style_from_spec(spec)
            self._style_loaded = True
        assert self._style is not None
        return self._style

    @property
    def font(self):
        return self._ensure_style().font

    @property
    def fill(self):
        return self._ensure_style().fill

    @property
    def border(self):
        return self._ensure_style().border

    @property
    def alignment(self):
        return self._ensure_style().alignment

    @property
    def protection(self):
        return self._ensure_style().protection

    @property
    def number_format(self) -> str:
        return self._ensure_style().number_format

    @property
    def has_style(self) -> bool:
        return not is_default_spec(self._ensure_style().to_spec())

    def __repr__(self) -> str:
        return f"<ReadOnlyCell {self._worksheet.title!r}.{self.coordinate}>"

    def __eq__(self, other: object) -> bool:
        if isinstance(other, ReadOnlyCell):
            return (
                self._worksheet is other._worksheet
                and self._row == other._row
                and self._column == other._column
            )
        return NotImplemented

    def __hash__(self) -> int:
        return hash((id(self._worksheet), self._row, self._column))


class ReadOnlyWorksheet:
    """A worksheet backed directly by a native ``NativeReader``."""

    def __init__(self, book: "ReadOnlyWorkbook", native: _core.NativeReader, name: str, meta: tuple[str, str, str]) -> None:
        self._book = book
        self._reader = native
        self._name = name
        self._data_only = book._data_only
        _title, _typ, visibility = meta
        self._sheet_state = visibility
        # Worksheet parsing is lazy: opening a workbook only reads workbook
        # metadata.  Dimensions, merges and hyperlinks are fetched on demand
        # so an unused or pathologically large sheet never blocks opening.
        self._max_row: int | None = None
        self._max_col: int | None = None
        self._merged_cells: _ReadOnlyMergedCells | None = None
        self._hyperlinks: list[_Hyperlink] | None = None

    def _ensure_dimensions(self) -> None:
        if self._max_row is None or self._max_col is None:
            _min_r, _min_c, max_r, max_c = self._reader.sheet_bounds(self._name)
            if max_r >= 0:
                self._max_row = max_r + 1
                self._max_col = max_c + 1
            else:
                self._max_row = 0
                self._max_col = 0

    @property
    def title(self) -> str:
        return self._name

    @property
    def name(self) -> str:
        return self._name

    @property
    def sheet_state(self) -> str:
        return self._sheet_state

    @property
    def max_row(self) -> int:
        self._ensure_dimensions()
        assert self._max_row is not None
        return self._max_row

    @property
    def max_column(self) -> int:
        self._ensure_dimensions()
        assert self._max_col is not None
        return self._max_col

    @property
    def merged_cells(self) -> _ReadOnlyMergedCells:
        if self._merged_cells is None:
            merged = [
                range_to_string(r1 + 1, c1 + 1, r2 + 1, c2 + 1)
                for r1, c1, r2, c2 in self._reader.merged_ranges(self._name)
            ]
            self._merged_cells = _ReadOnlyMergedCells(self, merged)
        return self._merged_cells

    @property
    def min_row(self) -> int:
        return 1

    @property
    def min_column(self) -> int:
        return 1

    def calculate_dimension(self, force: bool = False) -> str:
        del force
        self._ensure_dimensions()
        assert self._max_row is not None and self._max_col is not None
        if self._max_row < 1 or self._max_col < 1:
            return "A1:A1"
        return range_to_string(1, 1, self._max_row, self._max_col)

    @property
    def dimensions(self) -> str:
        return self.calculate_dimension()

    @property
    def hyperlinks(self) -> list[_Hyperlink]:
        if self._hyperlinks is None:
            links: list[_Hyperlink] = []
            for ref, target, location, display, tooltip in self._reader.hyperlinks(self._name):
                if display is None:
                    # Excel stores the display text in the anchor cell rather
                    # than in the relationship; fall back to the cell value.
                    try:
                        min_row, min_col, _max_row, _max_col = parse_range(ref)
                        cell_value = self._reader.get_cell(
                            self._name, min_row, min_col, self._data_only
                        )
                        if isinstance(cell_value, str):
                            display = cell_value
                    except (KeyError, ValueError, RuntimeError):
                        display = None
                links.append(_Hyperlink(ref, target, location, display, tooltip))
            self._hyperlinks = links
        return list(self._hyperlinks)

    def _resolve_bounds(
        self,
        min_row: int | None,
        max_row: int | None,
        min_col: int | None,
        max_col: int | None,
    ) -> tuple[int, int, int, int] | None:
        self._ensure_dimensions()
        assert self._max_row is not None and self._max_col is not None
        return _resolve_bounds(
            self._max_row, self._max_col, min_row, max_row, min_col, max_col
        )

    def cell(self, row: Any, column: Any = None, value: Any = None) -> ReadOnlyCell:
        if value is not None:
            raise TypeError("read-only worksheet cells cannot be modified")
        if isinstance(row, str):
            from .cell import parse_coordinate_arg

            row_num, col_num = parse_coordinate_arg(row, column)
        else:
            if column is None:
                raise TypeError("column is required when row is an integer")
            row_num, col_num = int(row), int(column)
        if row_num < 1 or col_num < 1:
            raise ValueError("row and column are one-based and must be >= 1")
        if row_num > MAX_ROW or col_num > MAX_COL:
            raise ValueError("cell coordinate exceeds Excel worksheet limits")
        return ReadOnlyCell(self, row_num, col_num, _loaded=False)

    def __getitem__(self, key: str) -> Any:
        if not isinstance(key, str):
            raise TypeError("worksheet indices must be cell references or ranges")
        if ":" in key:
            min_row, min_col, max_row, max_col = parse_range(key)
            return tuple(
                tuple(ReadOnlyCell(self, row, col, _loaded=False) for col in range(min_col, max_col + 1))
                for row in range(min_row, max_row + 1)
            )
        row, col = coordinate_to_tuple(key)
        return ReadOnlyCell(self, row, col, _loaded=False)

    def iter_rows(
        self,
        min_row: int | None = None,
        max_row: int | None = None,
        min_col: int | None = None,
        max_col: int | None = None,
        values_only: bool = False,
    ) -> Iterator[Any]:
        bounds = self._resolve_bounds(min_row, max_row, min_col, max_col)
        if bounds is None:
            return iter(())
        min_r, max_r, min_c, max_c = bounds
        if values_only:
            return self._reader.iter_rows(
                self._name, min_r, max_r, min_c, max_c, self._data_only
            )

        def _generate() -> Iterator[tuple[ReadOnlyCell, ...]]:
            for row in range(min_r, max_r + 1):
                yield tuple(
                    ReadOnlyCell(
                        self,
                        row,
                        col,
                        self._reader.get_cell(self._name, row, col, self._data_only),
                    )
                    for col in range(min_c, max_c + 1)
                )

        return _generate()

    def iter_cols(
        self,
        min_row: int | None = None,
        max_row: int | None = None,
        min_col: int | None = None,
        max_col: int | None = None,
        values_only: bool = False,
    ) -> Iterator[Any]:
        bounds = self._resolve_bounds(min_row, max_row, min_col, max_col)
        if bounds is None:
            return iter(())
        min_r, max_r, min_c, max_c = bounds

        def _generate() -> Iterator[tuple[Any, ...]]:
            for col in range(min_c, max_c + 1):
                items = []
                for row in range(min_r, max_r + 1):
                    value = self._reader.get_cell(self._name, row, col, self._data_only)
                    items.append(
                        value if values_only else ReadOnlyCell(self, row, col, value)
                    )
                yield tuple(items)

        return _generate()

    @property
    def values(self) -> Iterator[tuple[Any, ...]]:
        return self.iter_rows(values_only=True)

    def __iter__(self) -> Iterator[tuple[ReadOnlyCell, ...]]:
        return self.iter_rows()

    def __repr__(self) -> str:
        return f"<ReadOnlyWorksheet {self._name!r}>"


class ReadOnlyWorkbook:
    """A streaming, read-only workbook view returned by ``load_workbook(read_only=True)``."""

    read_only = True

    def __init__(self, native: _core.NativeReader, data_only: bool = False) -> None:
        self._native = native
        self._data_only = bool(data_only)
        self._closed = False
        self.data_only = self._data_only
        metadata = native.sheet_metadata()
        self._sheets: list[ReadOnlyWorksheet] = [
            ReadOnlyWorksheet(self, native, name, (name, typ, visibility))
            for name, typ, visibility in metadata
        ]
        self._props = native.properties()
        self.properties = DocumentProperties.from_reader_dict(self._props)
        self.defined_names = DefinedNameDict()
        for name, formula in native.defined_names():
            if DocumentProperties.is_user_defined_name(name):
                self.defined_names[name] = formula

    @property
    def sheetnames(self) -> list[str]:
        return [sheet.title for sheet in self._sheets]

    @property
    def worksheets(self) -> list[ReadOnlyWorksheet]:
        return list(self._sheets)

    @property
    def sheets(self) -> list[ReadOnlyWorksheet]:
        return list(self._sheets)

    @property
    def active(self) -> ReadOnlyWorksheet | None:
        return self._sheets[0] if self._sheets else None

    def __len__(self) -> int:
        return len(self._sheets)

    def __iter__(self) -> Iterator[ReadOnlyWorksheet]:
        return iter(self._sheets)

    def __contains__(self, key: object) -> bool:
        if isinstance(key, str):
            lowered = key.lower()
            return any(sheet.title.lower() == lowered for sheet in self._sheets)
        return key in self._sheets

    def __getitem__(self, key: Any) -> ReadOnlyWorksheet:
        if isinstance(key, int) and not isinstance(key, bool):
            return self._sheets[key]
        if not isinstance(key, str):
            raise TypeError("worksheet key must be a name or an integer index")
        for sheet in self._sheets:
            if sheet.title == key:
                return sheet
        lowered = key.lower()
        for sheet in self._sheets:
            if sheet.title.lower() == lowered:
                return sheet
        raise KeyError(f"worksheet {key!r} does not exist")

    def index(self, sheet: Any) -> int:
        return self._sheets.index(sheet)

    @property
    def has_vba(self) -> bool:
        if self._closed:
            return False
        return bool(self._native.has_vba())

    @property
    def raw_properties(self) -> dict[str, Any]:
        return dict(self._props)

    def close(self) -> None:
        if not self._closed:
            self._native.close()
            self._closed = True

    def __enter__(self) -> "ReadOnlyWorkbook":
        return self

    def __exit__(self, exc_type: Any, exc: Any, tb: Any) -> None:
        self.close()

    def __repr__(self) -> str:
        return f"ReadOnlyWorkbook(sheets={self.sheetnames!r}, data_only={self._data_only})"


def load_workbook(
    filename: Any,
    *,
    read_only: bool = False,
    data_only: bool = False,
    keep_vba: bool = False,
    keep_links: bool = True,
    rich_text: bool = False,
    memory_mode: str | None = None,
    temp_dir: Any = None,
) -> Workbook | ReadOnlyWorkbook:
    """Open an Excel workbook.

    Parameters
    ----------
    filename:
        Path, ``bytes`` or a binary file-like object.  ``.xlsx``, ``.xlsm``,
        ``.xlsb``, ``.xls`` and ``.ods`` inputs are supported by the underlying
        calamine engine (styles and rich hyperlink metadata are available for
        OpenXML ``.xlsx``/``.xlsm`` files).
    read_only:
        Return a :class:`ReadOnlyWorkbook` backed directly by Rust.  This is
        the fastest read path and streams rows without building Python cell
        objects.
    data_only:
        Return cached formula results instead of formula strings.  When saving
        an editable workbook loaded with ``data_only=True`` the formulas are
        replaced by their cached values, matching openpyxl.
    keep_vba, keep_links, rich_text:
        Accepted for openpyxl signature compatibility.  VBA projects and rich
        text runs are not yet re-emitted when saving; plain workbooks are
        unaffected.  Use :func:`ropenpyxl.copy_workbook` with
        ``preserve_vba=True`` for byte-level VBA preservation.
    memory_mode, temp_dir:
        Forwarded to the native writer used when saving an editable workbook.
        Loaded workbooks always save in ``standard`` mode so random-access
        edits can be replayed safely.
    """
    for flag_name, flag_value in (
        ("read_only", read_only),
        ("data_only", data_only),
        ("keep_vba", keep_vba),
        ("keep_links", keep_links),
        ("rich_text", rich_text),
    ):
        if not isinstance(flag_value, bool):
            raise TypeError(f"{flag_name} must be a bool")
    native, _label = open_native_reader(filename)
    if read_only:
        return ReadOnlyWorkbook(native, data_only=data_only)
    if memory_mode not in (None, "standard"):
        raise ValueError(
            "editable loaded workbooks always use standard memory mode; "
            "use read_only=True for streaming reads or Workbook(write_only=True)"
        )
    workbook = Workbook(_from_reader=native, _data_only=data_only)
    workbook._keep_vba = bool(keep_vba)
    workbook._keep_links = bool(keep_links)
    workbook._rich_text = bool(rich_text)
    return workbook
