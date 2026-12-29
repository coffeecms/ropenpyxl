"""Editable cell objects used by :class:`ropenpyxl.Worksheet`."""

from __future__ import annotations

import datetime as _dt
import decimal
from typing import Any

from .styles import (
    Alignment,
    Border,
    Font,
    PatternFill,
    Protection,
    StyleBundle,
    is_default_spec,
    spec_key,
    style_from_spec,
)
from .utils import coordinate_from_string, get_column_letter

__all__ = ["Cell"]

_ERROR_VALUES = {
    "#NULL!",
    "#DIV/0!",
    "#VALUE!",
    "#REF!",
    "#NAME?",
    "#NUM!",
    "#N/A",
    "#GETTING_DATA",
    "#SPILL!",
    "#CALC!",
}


class Cell:
    """A single worksheet cell with openpyxl-compatible properties."""

    __slots__ = (
        "_worksheet",
        "_row",
        "_column",
        "_value",
        "_style",
        "_style_loaded",
        "_loaded",
        "_dirty",
        "_orig_style_key",
        "_as_string",
        "_cached_result",
    )

    def __init__(self, worksheet: Any, row: int, column: int) -> None:
        self._worksheet = worksheet
        self._row = row
        self._column = column
        self._value: Any = None
        self._style: StyleBundle | None = None
        self._style_loaded = False
        self._loaded = worksheet._from_reader is None
        self._dirty = False
        self._orig_style_key: str | None = None
        self._as_string = False
        self._cached_result: str | None = None
        if self._loaded:
            self._style = StyleBundle()
            self._orig_style_key = spec_key(self._style.to_spec())

    # ----- lazy loading from the native reader -----------------------------

    def _ensure_loaded(self) -> None:
        if self._loaded:
            if self._style is None:
                self._style = StyleBundle()
            return
        self._worksheet._load_cell_into(self)
        self._loaded = True
        if self._style is None:
            self._style = StyleBundle()
        self._orig_style_key = spec_key(self._style.to_spec())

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
    def parent(self) -> Any:
        return self._worksheet

    def offset(self, row: int = 0, column: int = 0) -> "Cell":
        return self._worksheet.cell(self._row + row, self._column + column)

    # ----- value ------------------------------------------------------------

    @property
    def value(self) -> Any:
        self._ensure_loaded()
        return self._value

    @value.setter
    def value(self, new_value: Any) -> None:
        if isinstance(new_value, str) and new_value.startswith("=") and not new_value[1:].strip():
            raise ValueError("formula cannot be empty; use write_string() for a literal '='")
        self._ensure_loaded()
        self._value = new_value
        self._as_string = False
        self._cached_result = None
        # Match openpyxl: assigning a date/time value gives an unformatted
        # cell a sensible default number format so Excel displays it as a date.
        if (
            isinstance(new_value, (_dt.datetime, _dt.date, _dt.time, _dt.timedelta))
            and self._style is not None
            and self._style.number_format in ("General", "", None)
        ):
            if isinstance(new_value, _dt.timedelta):
                self._style.number_format = "[h]:mm:ss"
            elif isinstance(new_value, _dt.time):
                self._style.number_format = "hh:mm:ss"
            elif isinstance(new_value, _dt.datetime):
                self._style.number_format = "yyyy-mm-dd hh:mm:ss"
            else:
                self._style.number_format = "yyyy-mm-dd"
        self._mark_dirty()

    @property
    def data_type(self) -> str:
        value = self.value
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
            if value in _ERROR_VALUES:
                return "e"
            return "s"
        return "s"

    @property
    def is_date(self) -> bool:
        self._ensure_loaded()
        if isinstance(self._value, (_dt.datetime, _dt.date, _dt.time)):
            return True
        if isinstance(self._value, (int, float)) and not isinstance(self._value, bool):
            fmt = self.number_format.lower()
            return any(token in fmt for token in ("yy", "dd", "mm", "hh", "ss"))
        return False

    def _set_literal_value(self, value: Any) -> None:
        self._ensure_loaded()
        self._value = value
        self._as_string = True
        self._cached_result = None
        self._mark_dirty()

    def _set_formula(self, formula: str, cached_result: Any = None) -> None:
        self._ensure_loaded()
        if not isinstance(formula, str):
            raise TypeError("formula must be a string")
        text = formula if formula.startswith("=") else "=" + formula
        if text.strip() == "=":
            raise ValueError("formula cannot be empty")
        self._value = text
        self._as_string = False
        self._cached_result = None if cached_result is None else str(cached_result)
        self._mark_dirty()

    # ----- style properties -------------------------------------------------

    @property
    def font(self) -> Font:
        self._ensure_loaded()
        return self._style.font

    @font.setter
    def font(self, value: Font | dict[str, Any]) -> None:
        self._ensure_loaded()
        self._style.font = value if isinstance(value, Font) else Font(**value)
        self._mark_dirty()

    @property
    def fill(self) -> PatternFill:
        self._ensure_loaded()
        return self._style.fill

    @fill.setter
    def fill(self, value: PatternFill | dict[str, Any]) -> None:
        self._ensure_loaded()
        self._style.fill = value if isinstance(value, PatternFill) else PatternFill(**value)
        self._mark_dirty()

    @property
    def border(self) -> Border:
        self._ensure_loaded()
        return self._style.border

    @border.setter
    def border(self, value: Border | dict[str, Any]) -> None:
        self._ensure_loaded()
        self._style.border = value if isinstance(value, Border) else Border(**value)
        self._mark_dirty()

    @property
    def alignment(self) -> Alignment:
        self._ensure_loaded()
        return self._style.alignment

    @alignment.setter
    def alignment(self, value: Alignment | dict[str, Any]) -> None:
        self._ensure_loaded()
        self._style.alignment = value if isinstance(value, Alignment) else Alignment(**value)
        self._mark_dirty()

    @property
    def protection(self) -> Protection:
        self._ensure_loaded()
        return self._style.protection

    @protection.setter
    def protection(self, value: Protection | dict[str, Any]) -> None:
        self._ensure_loaded()
        self._style.protection = (
            value if isinstance(value, Protection) else Protection(**value)
        )
        self._mark_dirty()

    @property
    def number_format(self) -> str:
        self._ensure_loaded()
        return self._style.number_format

    @number_format.setter
    def number_format(self, value: str) -> None:
        self._ensure_loaded()
        self._style.number_format = str(value) if value is not None else "General"
        self._mark_dirty()

    @property
    def has_style(self) -> bool:
        self._ensure_loaded()
        return not is_default_spec(self.style_spec)

    @property
    def style_spec(self) -> dict[str, Any]:
        self._ensure_loaded()
        return self._style.to_spec()

    def _apply_style_spec(self, spec: dict[str, Any] | None, mark_dirty: bool = True) -> None:
        self._style = style_from_spec(spec)
        self._loaded = True
        if mark_dirty:
            if self._orig_style_key is None:
                self._orig_style_key = spec_key(style_from_spec(None).to_spec())
            self._mark_dirty()

    def _style_changed(self) -> bool:
        if self._orig_style_key is None:
            return True
        return spec_key(self.style_spec) != self._orig_style_key

    @property
    def style_id(self) -> int:
        """Stable identifier derived from the canonical style description."""
        return hash(spec_key(self.style_spec)) & 0xFFFFFFFF

    def _mark_dirty(self) -> None:
        if not self._dirty:
            self._dirty = True
        self._worksheet._mark_cell_dirty(self._row, self._column)

    def __repr__(self) -> str:
        sheet = getattr(self._worksheet, "title", "?")
        return f"<Cell '{sheet}'.{self.coordinate}>"

    def __eq__(self, other: object) -> bool:
        if isinstance(other, Cell):
            return self._worksheet is other._worksheet and self._row == other._row and self._column == other._column
        return NotImplemented

    def __hash__(self) -> int:
        return hash((id(self._worksheet), self._row, self._column))


def parse_coordinate_arg(row: Any, column: Any = None) -> tuple[int, int]:
    """Parse flexible ``(row, column)`` or ``'A1'`` cell arguments."""
    if isinstance(row, str):
        if column is not None:
            raise TypeError("column cannot be combined with an A1 coordinate string")
        col_letters, row_num = coordinate_from_string(row)
        from .utils import column_index_from_string

        return row_num, column_index_from_string(col_letters)
    if isinstance(row, bool) or not isinstance(row, int):
        raise TypeError("row must be an integer or an A1 coordinate string")
    if isinstance(column, bool) or not isinstance(column, int):
        raise TypeError("column must be an integer")
    if row < 1:
        raise ValueError("row must be >= 1")
    if column < 1:
        raise ValueError("column must be >= 1")
    return row, column
