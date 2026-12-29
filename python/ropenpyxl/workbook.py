"""Workbook classes for ropenpyxl.

``Workbook`` covers both new editable workbooks and loaded workbooks;
``Workbook(write_only=True)`` is the streaming xlsxwriter-style path.
"""

from __future__ import annotations

import copy
import io
import os
from collections.abc import Mapping
from typing import Any

from . import _core
from .cell import Cell
from .styles import Format, coerce_format_spec, is_default_spec, spec_key, style_from_spec
from .utils import cell_name, parse_range
from .worksheet import Worksheet, WriteOnlyWorksheet, _normalize_state

__all__ = ["DocumentProperties", "Workbook"]

_INVALID_TITLE_CHARS = set("[]:*?/\\")


def _validate_sheet_title(title: Any) -> str:
    if not isinstance(title, str):
        raise TypeError("worksheet title must be a string")
    if not title:
        raise ValueError("worksheet title cannot be blank")
    if len(title) > 31:
        raise ValueError("worksheet title must be at most 31 characters")
    if any(char in _INVALID_TITLE_CHARS for char in title):
        raise ValueError("worksheet title cannot contain any of []:*?/\\")
    if title.startswith("'") or title.endswith("'"):
        raise ValueError("worksheet title cannot start or end with an apostrophe")
    return title


class DocumentProperties:
    """Workbook document properties (creator, title, subject, company, ...)."""

    _FIELDS = (
        "creator",
        "last_modified_by",
        "created",
        "modified",
        "title",
        "subject",
        "description",
        "keywords",
        "category",
        "company",
        "manager",
        "application",
        "custom_properties",
    )

    @staticmethod
    def is_user_defined_name(name: str) -> bool:
        """Whether a defined name is a user name (not an Excel built-in)."""
        return not str(name).startswith("_xlnm.")

    def __init__(self, **kwargs: Any) -> None:
        self.creator: str | None = kwargs.get("creator", "MintSource")
        self.last_modified_by: str | None = kwargs.get("last_modified_by")
        self.created: str | None = kwargs.get("created")
        self.modified: str | None = kwargs.get("modified")
        self.title: str | None = kwargs.get("title")
        self.subject: str | None = kwargs.get("subject")
        self.description: str | None = kwargs.get("description")
        self.keywords: str | None = kwargs.get("keywords")
        self.category: str | None = kwargs.get("category")
        self.company: str | None = kwargs.get("company")
        self.manager: str | None = kwargs.get("manager")
        self.application: str | None = kwargs.get("application")
        self.custom_properties: dict[str, Any] = dict(kwargs.get("custom_properties") or {})

    def to_native_dict(self) -> dict[str, Any]:
        return {
            "title": self.title,
            "subject": self.subject,
            "creator": self.creator,
            "author": self.creator,
            "manager": self.manager,
            "company": self.company,
            "category": self.category,
            "keywords": self.keywords,
            "description": self.description,
            "comments": self.description,
            "custom_properties": self.custom_properties,
        }

    @classmethod
    def from_reader_dict(cls, data: Mapping[str, Any]) -> "DocumentProperties":
        props = cls(
            creator=data.get("creator"),
            last_modified_by=data.get("last_modified_by"),
            created=data.get("created"),
            modified=data.get("modified"),
            title=data.get("title"),
            subject=data.get("subject"),
            description=data.get("description"),
            keywords=data.get("keywords"),
            category=data.get("category"),
            company=data.get("company"),
            manager=data.get("manager"),
            application=data.get("application"),
            custom_properties=data.get("custom_properties") or {},
        )
        return props

    def __repr__(self) -> str:
        return f"DocumentProperties(title={self.title!r}, creator={self.creator!r})"


class DefinedNameDict(dict):
    """Dictionary of workbook defined names (name -> reference/formula)."""

    def add(self, name: str, attr_text: str) -> None:
        if not isinstance(name, str) or not name:
            raise ValueError("defined name must be a non-empty string")
        self[name] = attr_text

    def __setitem__(self, key: str, value: str) -> None:
        if isinstance(value, Mapping):
            value = value.get("attr_text", value.get("value"))
        if not isinstance(key, str) or not key:
            raise ValueError("defined name must be a non-empty string")
        if not isinstance(value, str) or not value:
            raise ValueError("defined name formula must be a non-empty string")
        super().__setitem__(key, value)


class Workbook:
    """An Excel workbook.

    Parameters
    ----------
    write_only:
        When ``True``, worksheets are written directly to the native Rust
        writer and cannot be read back.  This is the fastest, lowest-memory
        mode and mirrors ``openpyxl.Workbook(write_only=True)`` /
        ``xlsxwriter.Workbook``.
    memory_mode:
        ``"standard"`` (default for editable workbooks), ``"low_memory"``
        (default for write-only) or ``"constant_memory"``.
    temp_dir:
        Optional directory for temporary row-spool files used by the
        low-memory modes.
    """

    def __init__(
        self,
        write_only: bool = False,
        *,
        memory_mode: str | None = None,
        temp_dir: Any = None,
        _from_reader: Any = None,
        _data_only: bool = False,
    ) -> None:
        self._write_only = bool(write_only)
        self._closed = False
        self._loaded = _from_reader is not None
        self._reader = _from_reader
        self._data_only = bool(_data_only)
        self._sheets: list[Any] = []
        self._active_index = 0
        self._fmt_ids: dict[str, int] = {}
        self._temp_dir = os.fspath(temp_dir) if temp_dir is not None else None
        self._default_row_height: float | None = None

        if self._loaded:
            mode = "standard"
            self._native = None
        elif self._write_only:
            mode = memory_mode or "low_memory"
            if mode not in ("standard", "low_memory", "constant_memory"):
                raise ValueError(
                    "memory_mode must be 'standard', 'low_memory' or 'constant_memory'"
                )
            self._native = _core.NativeWriter(mode, self._temp_dir)
        else:
            mode = memory_mode or "standard"
            if mode not in ("standard", "low_memory", "constant_memory"):
                raise ValueError(
                    "memory_mode must be 'standard', 'low_memory' or 'constant_memory'"
                )
            self._native = None
        self._memory_mode = mode

        self.properties = DocumentProperties()
        self.defined_names = DefinedNameDict()

        if self._loaded:
            self._initialise_from_reader()
        elif self._write_only:
            # Write-only workbooks start empty; call add_worksheet()/create_sheet().
            pass
        else:
            self._sheets.append(Worksheet(self, "Sheet"))

    # ----- loaded workbook --------------------------------------------------

    def _initialise_from_reader(self) -> None:
        reader = self._reader
        for name, _typ, visibility in reader.sheet_metadata():
            sheet = Worksheet(
                self,
                name,
                _from_reader=reader,
                _orig_name=name,
                _data_only=self._data_only,
                _sheet_state=visibility,
            )
            self._sheets.append(sheet)
        self.properties = DocumentProperties.from_reader_dict(reader.properties())
        for name, formula in reader.defined_names():
            if DocumentProperties.is_user_defined_name(name):
                self.defined_names[name] = formula
        self._active_index = 0

    # ----- state ------------------------------------------------------------

    def _check_open(self) -> None:
        if self._closed:
            raise RuntimeError("workbook is closed")

    @property
    def write_only(self) -> bool:
        return self._write_only

    @property
    def loaded(self) -> bool:
        return self._loaded

    @property
    def memory_mode(self) -> str:
        return self._memory_mode

    @property
    def sheetnames(self) -> list[str]:
        return [sheet.title for sheet in self._sheets]

    @property
    def worksheets(self) -> list[Any]:
        return list(self._sheets)

    @property
    def sheets(self) -> list[Any]:
        return list(self._sheets)

    def __len__(self) -> int:
        return len(self._sheets)

    def __iter__(self):
        return iter(self._sheets)

    def __contains__(self, item: object) -> bool:
        if isinstance(item, str):
            lowered = item.lower()
            return any(sheet.title.lower() == lowered for sheet in self._sheets)
        return item in self._sheets

    def __getitem__(self, key: Any) -> Any:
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

    def __delitem__(self, key: Any) -> None:
        self.remove(key)

    def index(self, sheet: Any) -> int:
        if isinstance(sheet, str):
            lowered = sheet.lower()
            for idx, candidate in enumerate(self._sheets):
                if candidate.title.lower() == lowered:
                    return idx
            raise KeyError(f"worksheet {sheet!r} does not exist")
        try:
            return self._sheets.index(sheet)
        except ValueError as exc:
            raise ValueError("worksheet is not part of this workbook") from exc

    @property
    def active(self) -> Any:
        if not self._sheets:
            return None
        if self._active_index >= len(self._sheets):
            self._active_index = len(self._sheets) - 1
        return self._sheets[self._active_index]

    @active.setter
    def active(self, value: Any) -> None:
        self._check_open()
        if isinstance(value, int) and not isinstance(value, bool):
            if not 0 <= value < len(self._sheets):
                raise IndexError("active sheet index out of range")
            self._active_index = value
            return
        self._active_index = self.index(value)

    def _set_active_sheet(self, worksheet: Any) -> None:
        self._active_index = self.index(worksheet)

    # ----- sheet management -------------------------------------------------

    def _unique_title(self, base: str = "Sheet") -> str:
        existing = {sheet.title.lower() for sheet in self._sheets}
        if base.lower() not in existing:
            return base
        counter = 1
        while f"{base}{counter}".lower() in existing:
            counter += 1
        return f"{base}{counter}"

    def _validate_new_title(self, title: Any) -> str:
        title = _validate_sheet_title(title)
        lowered = title.lower()
        for sheet in self._sheets:
            if sheet.title.lower() == lowered:
                raise ValueError(f"worksheet title {title!r} is already in use")
        return title

    def create_sheet(self, title: Any = None, index: int | None = None) -> Any:
        self._check_open()
        if title is None:
            title = self._unique_title()
        title = self._validate_new_title(title)

        if self._write_only:
            if index is not None and index != len(self._sheets):
                raise NotImplementedError(
                    "inserting sheets at arbitrary positions is not supported in write-only mode"
                )
            idx = self._native.add_sheet(title)
            sheet = WriteOnlyWorksheet(self, idx, title)
            self._sheets.append(sheet)
            return sheet

        if index is None:
            index = len(self._sheets)
        if not isinstance(index, int) or isinstance(index, bool):
            raise TypeError("index must be an integer or None")
        sheet = Worksheet(self, title)
        self._sheets.insert(index, sheet)
        if index <= self._active_index and len(self._sheets) > 1:
            self._active_index += 1
        return sheet

    def add_worksheet(self, name: Any = None) -> Any:
        return self.create_sheet(name)

    def remove(self, worksheet: Any) -> None:
        self._check_open()
        if self._write_only:
            raise NotImplementedError("sheets cannot be removed in write-only mode")
        idx = self.index(worksheet)
        removed = self._sheets.pop(idx)
        if self._sheets:
            if idx < self._active_index:
                self._active_index -= 1
            elif idx == self._active_index:
                self._active_index = min(idx, len(self._sheets) - 1)
        else:
            self._active_index = 0
        removed._parent = None

    def remove_sheet(self, worksheet: Any) -> None:
        self.remove(worksheet)

    def _rename_sheet(self, worksheet: Any, new_title: Any) -> None:
        self._check_open()
        if worksheet not in self._sheets:
            raise ValueError("worksheet is not part of this workbook")
        title = _validate_sheet_title(new_title)
        lowered = title.lower()
        for other in self._sheets:
            if other is not worksheet and other.title.lower() == lowered:
                raise ValueError(f"worksheet title {title!r} is already in use")
        if self._write_only:
            self._native.set_sheet_name(worksheet._index, title)
        worksheet._title = title

    # ----- formats ----------------------------------------------------------

    def add_format(self, properties: Mapping[str, Any] | None = None, **kwargs: Any) -> Format:
        self._check_open()
        return Format(properties, **kwargs)

    def _format_id(self, fmt: Any) -> int | None:
        spec = coerce_format_spec(fmt)
        if spec is None:
            return None
        if isinstance(fmt, Format):
            key = fmt.key()
        else:
            key = spec_key(spec)
        existing = self._fmt_ids.get(key)
        if existing is not None:
            return existing
        fmt_id = self._native.intern_format(key, spec)
        self._fmt_ids[key] = fmt_id
        return fmt_id

    def define_name(self, name: str, formula: str) -> None:
        self._check_open()
        self.defined_names[name] = formula

    # ----- closing ----------------------------------------------------------

    def close(self) -> None:
        if self._closed:
            return
        self._closed = True
        if self._write_only:
            self._native = None
        elif self._reader is not None:
            try:
                self._reader.close()
            finally:
                self._reader = None

    def __enter__(self) -> "Workbook":
        return self

    def __exit__(self, exc_type: Any, exc: Any, tb: Any) -> None:
        self.close()

    # ----- saving -----------------------------------------------------------

    def _validate_sheets_for_save(self) -> None:
        if not self._sheets:
            raise ValueError("workbook must contain at least one worksheet")
        if not any(sheet.sheet_state == "visible" for sheet in self._sheets):
            raise ValueError("at least one worksheet must be visible")

    def _write_output(self, filename: Any, native: _core.NativeWriter) -> None:
        if hasattr(filename, "write"):
            data = native.to_bytes()
            filename.write(data)
            return
        path = os.fspath(filename)
        native.save(path)

    def _save_write_only(self, filename: Any) -> None:
        self._validate_sheets_for_save()
        native = self._native
        if native is None:
            raise RuntimeError("workbook is closed")
        native.set_properties(self.properties.to_native_dict())
        for name, formula in self.defined_names.items():
            native.define_name(name, str(formula))
        if self._default_row_height is not None:
            native.set_default_row_height(self._default_row_height)
        active = self._active_index if 0 <= self._active_index < len(self._sheets) else 0
        native.set_active_sheet(active)
        self._write_output(filename, native)
        self._closed = True

    def _build_native_for_save(self) -> _core.NativeWriter:
        native = _core.NativeWriter(self._memory_mode, self._temp_dir)
        fmt_ids: dict[str, int] = {}

        def fmt_id_for_spec(spec: Mapping[str, Any] | None) -> int | None:
            if spec is None or is_default_spec(spec):
                return None
            key = spec_key(spec)
            existing = fmt_ids.get(key)
            if existing is None:
                existing = native.intern_format(key, dict(spec))
                fmt_ids[key] = existing
            return existing

        def fmt_id_for_format(fmt: Any) -> int | None:
            spec = coerce_format_spec(fmt)
            return fmt_id_for_spec(spec)

        for index, sheet in enumerate(self._sheets):
            if sheet._from_reader is not None and sheet._orig_name is not None:
                self._save_loaded_sheet(native, index, sheet, fmt_id_for_spec, fmt_id_for_format)
            else:
                self._save_new_sheet(native, index, sheet, fmt_id_for_spec, fmt_id_for_format)

        if self._default_row_height is not None:
            native.set_default_row_height(self._default_row_height)
        native.set_properties(self.properties.to_native_dict())
        for name, formula in self.defined_names.items():
            native.define_name(name, str(formula))
        active = self._active_index if 0 <= self._active_index < len(self._sheets) else 0
        native.set_active_sheet(active)
        return native

    def _apply_sheet_properties(
        self,
        native: _core.NativeWriter,
        index: int,
        sheet: Any,
        fmt_id_for_format: Any,
        *,
        include_state: bool = True,
    ) -> None:
        if include_state:
            native.set_sheet_state(index, sheet.sheet_state)
        if sheet._freeze is not None:
            native.freeze_panes(index, sheet._freeze[0], sheet._freeze[1])
            if sheet._freeze_top is not None:
                native.freeze_panes_top_cell(index, sheet._freeze_top[0], sheet._freeze_top[1])
        if sheet._auto_filter is not None:
            min_row, min_col, max_row, max_col = parse_range(sheet._auto_filter)
            native.autofilter(index, min_row - 1, min_col - 1, max_row - 1, max_col - 1)
        if sheet._tab_color is not None:
            native.set_tab_color(index, sheet._tab_color)
        if sheet._zoom is not None:
            native.set_zoom(index, sheet._zoom)
        if sheet._show_gridlines is not None:
            native.set_gridlines(index, sheet._show_gridlines)
        if sheet._right_to_left:
            native.set_right_to_left(index, True)

    def _apply_column_row_settings(
        self,
        native: _core.NativeWriter,
        index: int,
        sheet: Worksheet,
        fmt_id_for_spec: Any,
    ) -> None:
        col_indices = sorted(set(sheet._col_dims) | set(sheet._col_formats))
        for col in col_indices:
            dim = sheet._col_dims.get(col)
            width = dim.width if dim is not None else None
            hidden = bool(dim.hidden) if dim is not None else False
            spec = sheet._col_formats.get(col)
            fid = fmt_id_for_spec(spec) if spec is not None else None
            if width is not None or hidden or fid is not None:
                native.set_column(index, col, col, width, fid, hidden)
        row_indices = sorted(set(sheet._row_dims) | set(sheet._row_formats))
        for row0 in row_indices:
            dim = sheet._row_dims.get(row0)
            height = dim.height if dim is not None else None
            hidden = bool(dim.hidden) if dim is not None else False
            spec = sheet._row_formats.get(row0)
            fid = fmt_id_for_spec(spec) if spec is not None else None
            if height is not None or hidden or fid is not None:
                native.set_row(index, row0, height, fid, hidden)

    def _write_cell_model(
        self,
        native: _core.NativeWriter,
        index: int,
        row0: int,
        col0: int,
        cell: Cell,
        fmt_id_for_spec: Any,
        *,
        fresh_sheet: bool,
    ) -> None:
        cell._ensure_loaded()
        value = cell._value
        spec = cell.style_spec
        fid = fmt_id_for_spec(spec)

        if value is None:
            if fresh_sheet:
                if fid is not None:
                    native.write_blank(index, row0, col0, fid)
            else:
                native.clear_cell(index, row0, col0)
                if fid is not None:
                    native.write_blank(index, row0, col0, fid)
            return

        if cell._as_string and isinstance(value, str):
            if not fresh_sheet:
                native.clear_cell_format(index, row0, col0)
            native.write_string(index, row0, col0, value, fid)
            return

        if isinstance(value, str) and value.startswith("="):
            native.write_formula(index, row0, col0, value, cell._cached_result, fid)
            return

        native.write_cell(index, row0, col0, value, fid)

    def _apply_merges_to_native(
        self, native: _core.NativeWriter, index: int, sheet: Worksheet, fmt_id_for_spec: Any
    ) -> None:
        for coord, (min_row, min_col, max_row, max_col) in sheet._merges.items():
            del coord
            top_left = sheet._cells.get((min_row, min_col))
            if top_left is None and sheet._from_reader is not None:
                # Loading merged top-left values from the source is required
                # when merges are re-applied after a Python-side merge edit.
                top_left = sheet._get_or_create_cell(min_row, min_col)
            if top_left is not None:
                top_left._ensure_loaded()
                top_spec = top_left.style_spec
                top_fid = fmt_id_for_spec(top_spec)
                top_value = top_left._value
                top_as_string = top_left._as_string
                top_cached = top_left._cached_result
            else:
                top_fid = None
                top_value = None
                top_as_string = False
                top_cached = None
            native.merge_range(
                index, min_row - 1, min_col - 1, max_row - 1, max_col - 1, "", top_fid
            )
            if top_value is not None:
                if top_as_string and isinstance(top_value, str):
                    native.write_string(
                        index, min_row - 1, min_col - 1, top_value, top_fid
                    )
                elif isinstance(top_value, str) and top_value.startswith("="):
                    native.write_formula(
                        index, min_row - 1, min_col - 1, top_value, top_cached, top_fid
                    )
                else:
                    native.write_cell(
                        index, min_row - 1, min_col - 1, top_value, top_fid
                    )

    def _apply_hyperlinks_and_images(
        self, native: _core.NativeWriter, index: int, sheet: Worksheet, fmt_id_for_spec: Any
    ) -> None:
        for (row0, col0), (url, text, tooltip) in sheet._new_hyperlinks.items():
            cell = sheet._cells.get((row0 + 1, col0 + 1))
            fid = None
            if cell is not None:
                cell._ensure_loaded()
                fid = fmt_id_for_spec(cell.style_spec)
            native.write_url(index, row0, col0, url, text, tooltip, fid)
        for row, col, path, scale_w, scale_h, off_x, off_y in sheet._images:
            native.insert_image(index, row, col, path, scale_w, scale_h, off_x, off_y)

    def _save_new_sheet(
        self,
        native: _core.NativeWriter,
        index: int,
        sheet: Worksheet,
        fmt_id_for_spec: Any,
        fmt_id_for_format: Any,
    ) -> None:
        added = native.add_sheet(sheet._title)
        if added != index:
            raise RuntimeError("internal sheet index mismatch while saving")
        self._apply_sheet_properties(native, index, sheet, fmt_id_for_format)
        self._apply_column_row_settings(native, index, sheet, fmt_id_for_spec)

        merge_bounds = list(sheet._merges.values()) if sheet._merges else []
        for (row1, col1) in sorted(sheet._cells):
            cell = sheet._cells[(row1, col1)]
            if merge_bounds and any(
                r1 <= row1 <= r2 and c1 <= col1 <= c2 and (row1, col1) != (r1, c1)
                for r1, c1, r2, c2 in merge_bounds
            ):
                continue
            self._write_cell_model(
                native, index, row1 - 1, col1 - 1, cell, fmt_id_for_spec, fresh_sheet=True
            )

        self._apply_merges_to_native(native, index, sheet, fmt_id_for_spec)
        self._apply_hyperlinks_and_images(native, index, sheet, fmt_id_for_spec)

    def _save_loaded_sheet(
        self,
        native: _core.NativeWriter,
        index: int,
        sheet: Worksheet,
        fmt_id_for_spec: Any,
        fmt_id_for_format: Any,
    ) -> None:
        preserve_merges = not sheet._merges_dirty
        added = native.import_sheet(
            sheet._from_reader,
            sheet._orig_name,
            sheet._title,
            sheet._data_only,
            True,
            not sheet._data_only,
            preserve_merges,
        )
        if added != index:
            raise RuntimeError("internal sheet index mismatch while importing")

        self._apply_sheet_properties(native, index, sheet, fmt_id_for_format)
        self._apply_column_row_settings(native, index, sheet, fmt_id_for_spec)

        # Overlay Python-side modifications.  New cells (not yet loaded) are
        # ignored unless they were modified; materialised cells are written
        # whenever their value or style differs from the original.
        for (row1, col1) in sorted(sheet._cells):
            cell = sheet._cells[(row1, col1)]
            if not cell._loaded:
                if not cell._dirty:
                    continue
                cell._ensure_loaded()
            modified = cell._dirty or cell._style_changed()
            if not modified:
                continue
            self._write_cell_model(
                native, index, row1 - 1, col1 - 1, cell, fmt_id_for_spec, fresh_sheet=False
            )

        if sheet._merges_dirty:
            self._apply_merges_to_native(native, index, sheet, fmt_id_for_spec)
        self._apply_hyperlinks_and_images(native, index, sheet, fmt_id_for_spec)

    def save(self, filename: Any) -> None:
        self._check_open()
        self._validate_sheets_for_save()
        if self._write_only:
            self._save_write_only(filename)
            return
        native = self._build_native_for_save()
        self._write_output(filename, native)

    def to_bytes(self) -> bytes:
        buffer = io.BytesIO()
        self.save(buffer)
        return buffer.getvalue()

    def __repr__(self) -> str:
        mode = "write_only" if self._write_only else ("loaded" if self._loaded else "editable")
        return f"Workbook(sheets={self.sheetnames!r}, mode={mode!r})"
