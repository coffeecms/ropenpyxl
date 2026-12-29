"""High-level record helpers: read Excel rows as dictionaries and write them back."""

from __future__ import annotations

import os
import shutil
from collections.abc import Iterable, Iterator, Mapping, Sequence
from typing import Any

from . import _core
from .readonly import load_workbook, open_native_reader
from .utils import MAX_COL, get_column_letter
from .workbook import Workbook

__all__ = [
    "copy_workbook",
    "iter_excel",
    "read_dataframe",
    "read_excel",
    "read_records",
    "write_dataframe",
    "write_excel",
    "write_records",
]


def _select_sheet(workbook: Any, sheet_name: int | str) -> Any:
    if isinstance(sheet_name, bool):
        raise TypeError("sheet_name must be a name or a zero-based index")
    if isinstance(sheet_name, int):
        names = workbook.sheetnames
        if not 0 <= sheet_name < len(names):
            raise IndexError(f"sheet index {sheet_name} out of range for {len(names)} sheets")
        return workbook[names[sheet_name]]
    return workbook[sheet_name]


def _make_unique_headers(raw: Sequence[Any], min_col: int) -> list[str]:
    headers: list[str] = []
    seen: dict[str, int] = {}
    for offset, value in enumerate(raw):
        if value is None or value == "":
            base = f"Unnamed: {min_col + offset}"
        else:
            base = str(value)
        if base in seen:
            seen[base] += 1
            candidate = f"{base}_{seen[base]}"
            while candidate in seen:
                seen[base] += 1
                candidate = f"{base}_{seen[base]}"
            seen[candidate] = 0
            headers.append(candidate)
        else:
            seen[base] = 0
            headers.append(base)
    return headers


def _iter_records_from_worksheet(
    worksheet: Any,
    *,
    header: int | Sequence[str] | None,
    min_row: int | None,
    max_row: int | None,
    min_col: int | None,
    max_col: int | None,
    skip_blank_rows: bool,
) -> Iterator[dict[str, Any]]:
    min_c = 1 if min_col is None else int(min_col)
    max_c = worksheet.max_column if max_col is None else int(max_col)
    first_row = 1 if min_row is None else int(min_row)
    last_row = worksheet.max_row if max_row is None else int(max_row)
    if min_c < 1 or first_row < 1:
        raise ValueError("min_row and min_col are one-based and must be >= 1")
    if last_row < first_row or max_c < min_c:
        return
    width = max_c - min_c + 1
    if width > MAX_COL:
        raise ValueError("selected range is too wide")
    rows = worksheet.iter_rows(
        min_row=first_row, max_row=last_row, min_col=min_c, max_col=max_c, values_only=True
    )
    if isinstance(header, str):
        raise TypeError("header must be an int, a sequence of column names, or None")
    if isinstance(header, Sequence) and not isinstance(header, (bytes, bytearray)):
        keys = _make_unique_headers(list(header), min_c)
        if len(keys) < width:
            keys.extend(f"Unnamed: {min_c + i}" for i in range(len(keys), width))
        elif len(keys) > width:
            keys = keys[:width]
        data_rows = rows
    else:
        offset = 0 if header is None else int(header)
        if offset < 0:
            raise ValueError("header offset must be >= 0")
        header_row: tuple[Any, ...] | None = None
        for _ in range(offset + 1):
            try:
                header_row = next(rows)  # type: ignore[arg-type]
            except StopIteration:
                return
        if header is None:
            keys = [get_column_letter(min_c + i) for i in range(width)]
            data_rows = _chain_first(header_row, rows)  # type: ignore[arg-type]
        else:
            assert header_row is not None
            keys = _make_unique_headers(header_row, min_c)
            data_rows = rows  # type: ignore[assignment]
    for row in data_rows:
        values = tuple(row)
        if skip_blank_rows and all(value is None for value in values):
            continue
        yield {key: values[index] if index < len(values) else None for index, key in enumerate(keys)}


def _chain_first(first: tuple[Any, ...], rest: Iterator[Any]) -> Iterator[Any]:
    yield first
    yield from rest


def iter_excel(
    source: Any,
    sheet_name: int | str = 0,
    *,
    header: int | Sequence[str] | None = 0,
    data_only: bool = True,
    min_row: int | None = None,
    max_row: int | None = None,
    min_col: int | None = None,
    max_col: int | None = None,
    skip_blank_rows: bool = True,
) -> Iterator[dict[str, Any]]:
    """Stream records from one worksheet as dictionaries.

    The workbook is opened in read-only streaming mode and closed when the
    generator finishes or is closed.
    """
    workbook = load_workbook(source, read_only=True, data_only=data_only)
    try:
        worksheet = _select_sheet(workbook, sheet_name)
        yield from _iter_records_from_worksheet(
            worksheet,
            header=header,
            min_row=min_row,
            max_row=max_row,
            min_col=min_col,
            max_col=max_col,
            skip_blank_rows=skip_blank_rows,
        )
    finally:
        workbook.close()


def read_records(source: Any, sheet_name: int | str | None = 0, **kwargs: Any) -> Any:
    """Read records into memory.

    If ``sheet_name`` is ``None`` a dictionary mapping every sheet name to its
    records is returned.
    """
    if sheet_name is None:
        workbook = load_workbook(source, read_only=True, data_only=kwargs.get("data_only", True))
        try:
            return {
                name: list(
                    _iter_records_from_worksheet(
                        workbook[name],
                        header=kwargs.get("header", 0),
                        min_row=kwargs.get("min_row"),
                        max_row=kwargs.get("max_row"),
                        min_col=kwargs.get("min_col"),
                        max_col=kwargs.get("max_col"),
                        skip_blank_rows=kwargs.get("skip_blank_rows", True),
                    )
                )
                for name in workbook.sheetnames
            }
        finally:
            workbook.close()
    return list(iter_excel(source, sheet_name, **kwargs))


def read_excel(source: Any, sheet_name: int | str | None = 0, **kwargs: Any) -> Any:
    """Alias of :func:`read_records` with pandas-inspired naming."""
    return read_records(source, sheet_name, **kwargs)


def write_records(
    records: Iterable[Any],
    target: Any = None,
    *,
    sheet_name: str = "Sheet1",
    header: bool = True,
    columns: Sequence[str] | None = None,
    memory_mode: str = "low_memory",
    temp_dir: Any = None,
) -> bytes | None:
    """Write an iterable of mappings or row sequences to an xlsx workbook.

    When ``target`` is ``None`` the workbook bytes are returned.  Otherwise
    ``target`` may be a path or a binary file-like object and ``None`` is
    returned.
    """
    workbook = Workbook(write_only=True, memory_mode=memory_mode, temp_dir=temp_dir)
    worksheet = workbook.add_worksheet(sheet_name)
    iterator = iter(records)
    try:
        first = next(iterator)
    except StopIteration:
        first = None

    if first is None:
        if columns and header:
            worksheet.append(list(columns))
    elif isinstance(first, Mapping):
        headers = list(columns) if columns is not None else list(first.keys())
        if header:
            worksheet.append(headers)

        def mapping_rows() -> Iterator[list[Any]]:
            yield [first.get(key) for key in headers]
            for record in iterator:
                if not isinstance(record, Mapping):
                    raise TypeError("all records must be mappings when the first record is a mapping")
                yield [record.get(key) for key in headers]

        worksheet.append_rows(mapping_rows())
    else:
        if isinstance(first, (str, bytes, bytearray)):
            raise TypeError("each record must be a mapping or a sequence of cell values")
        first_row = list(first)
        if columns is not None and header:
            worksheet.append(list(columns))

        def sequence_rows() -> Iterator[Iterable[Any]]:
            yield first_row
            for record in iterator:
                if isinstance(record, Mapping):
                    raise TypeError("all records must be sequences when the first record is a sequence")
                yield record

        worksheet.append_rows(sequence_rows())

    if target is None:
        return workbook.to_bytes()
    workbook.save(target)
    return None


def write_excel(records: Iterable[Any], target: Any = None, **kwargs: Any) -> bytes | None:
    """Alias of :func:`write_records`."""
    return write_records(records, target, **kwargs)


def read_dataframe(
    source: Any,
    sheet_name: int | str = 0,
    *,
    header: int | Sequence[str] | None = 0,
    data_only: bool = True,
    columns: Sequence[str] | None = None,
    **kwargs: Any,
) -> Any:
    """Read a worksheet into a pandas ``DataFrame``.

    pandas is an optional dependency; an informative ``ImportError`` is raised
    when it is not installed.  Extra keyword arguments are forwarded to
    :func:`iter_excel`.
    """
    try:
        import pandas as pd  # type: ignore[import-not-found]
    except ImportError as exc:  # pragma: no cover - exercised when pandas is absent
        raise ImportError(
            "pandas is required for read_dataframe(); install it with 'pip install ropenpyxl[pandas]'"
        ) from exc

    rows = list(iter_excel(source, sheet_name, header=header, data_only=data_only, **kwargs))
    if columns is not None:
        return pd.DataFrame.from_records(rows, columns=list(columns))
    if rows:
        return pd.DataFrame.from_records(rows)
    return pd.DataFrame(columns=list(columns or [])) if columns is not None else pd.DataFrame()


def write_dataframe(
    dataframe: Any,
    target: Any = None,
    *,
    sheet_name: str = "Sheet1",
    index: bool = False,
    columns: Sequence[str] | None = None,
    header: bool = True,
    memory_mode: str = "low_memory",
) -> bytes | None:
    """Write a pandas ``DataFrame`` to an xlsx workbook.

    The DataFrame is streamed row-by-row through the native low-memory writer.
    Missing values (NaN, NaT, None) become empty cells.
    """
    if not hasattr(dataframe, "columns") or not hasattr(dataframe, "itertuples"):
        raise TypeError("dataframe must be a pandas DataFrame")
    selected = list(columns) if columns is not None else list(dataframe.columns)
    if index:
        selected = [dataframe.index.name or "index"] + selected
    frame = dataframe if columns is None else dataframe[list(columns)]

    workbook = Workbook(write_only=True, memory_mode=memory_mode)
    worksheet = workbook.add_worksheet(sheet_name)
    if header:
        worksheet.append(selected)

    def is_missing(value: Any) -> bool:
        if value is None:
            return True
        try:
            import pandas as pd  # type: ignore[import-not-found]

            result = pd.isna(value)
            return bool(result) if isinstance(result, (bool, int)) else False
        except Exception:  # pragma: no cover - defensive fallback for odd objects
            return False

    def rows() -> Iterator[list[Any]]:
        if index:
            for row_index, row in zip(frame.index, frame.itertuples(index=False, name=None)):
                yield [None if is_missing(value) else value for value in (row_index, *row)]
        else:
            for row in frame.itertuples(index=False, name=None):
                yield [None if is_missing(value) else value for value in row]

    worksheet.append_rows(rows())
    if target is None:
        return workbook.to_bytes()
    workbook.save(target)
    return None


def copy_workbook(
    source: Any,
    target: Any = None,
    *,
    data_only: bool = False,
    preserve_styles: bool = True,
    preserve_formulas: bool = True,
    preserve_vba: bool = False,
) -> bytes | None:
    """Copy an Excel workbook at native speed.

    Values, formulas, cell styles, merged ranges, hyperlinks, sheet visibility,
    document properties and defined names are preserved.  Charts, images,
    pivot tables and most worksheet-level layout (column widths, freeze panes)
    are not reconstructed by the copy path.

    With ``preserve_vba=True`` and a path source, the original file is copied
    byte-for-byte so that macros and every other OOXML part remain intact.
    """
    if preserve_vba:
        if not isinstance(source, (str, os.PathLike)):
            raise ValueError("preserve_vba=True requires a filesystem path source")
        src_path = os.fspath(source)
        if target is None:
            with open(src_path, "rb") as handle:
                return handle.read()
        dst_path = os.fspath(target)
        if os.path.abspath(src_path) != os.path.abspath(dst_path):
            shutil.copyfile(src_path, dst_path)
        return None

    reader, _label = open_native_reader(source)
    try:
        writer = _core.NativeWriter("standard")
        for name, _typ, _visibility in reader.sheet_metadata():
            writer.import_sheet(
                reader,
                name,
                name,
                bool(data_only),
                bool(preserve_styles),
                bool(preserve_formulas) and not data_only,
                True,
            )
        writer.set_properties(reader.properties())
        for name, formula in reader.defined_names():
            if not name.startswith("_xlnm."):
                writer.define_name(name, formula)
        if target is None:
            return writer.to_bytes()
        if hasattr(target, "write"):
            target.write(writer.to_bytes())
            return None
        writer.save(os.fspath(target))
        return None
    finally:
        reader.close()
