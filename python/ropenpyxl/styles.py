"""Style objects and format handling for ropenpyxl.

Two complementary APIs are provided:

* openpyxl-style value objects: :class:`Font`, :class:`PatternFill`,
  :class:`Border`, :class:`Side`, :class:`Alignment`, :class:`Protection`.
* xlsxwriter-style :class:`Format` objects created with ``add_format()``.

Both are converted to one canonical, JSON-serialisable style dictionary which
is what the Rust core consumes.
"""

from __future__ import annotations

import copy
import json
from collections.abc import Mapping
from typing import Any

from .utils import normalize_color

__all__ = [
    "Alignment",
    "Border",
    "Color",
    "DEFAULT_STYLE_SPEC",
    "Font",
    "Format",
    "PatternFill",
    "Protection",
    "Side",
    "StyleBundle",
    "coerce_format_spec",
    "is_default_spec",
    "spec_key",
    "style_from_spec",
]

# ---------------------------------------------------------------------------
# Normalisation tables
# ---------------------------------------------------------------------------

_PATTERN_NUMBERS = {
    0: None,
    1: "solid",
    2: "mediumGray",
    3: "darkGray",
    4: "lightGray",
    5: "darkHorizontal",
    6: "darkVertical",
    7: "darkDown",
    8: "darkUp",
    9: "darkGrid",
    10: "darkTrellis",
    11: "lightHorizontal",
    12: "lightVertical",
    13: "lightDown",
    14: "lightUp",
    15: "lightGrid",
    16: "lightTrellis",
    17: "gray125",
    18: "gray0625",
}

_PATTERN_NAMES = {
    "none": None,
    "solid": "solid",
    "mediumgray": "mediumGray",
    "medium_gray": "mediumGray",
    "darkgray": "darkGray",
    "dark_gray": "darkGray",
    "lightgray": "lightGray",
    "light_gray": "lightGray",
    "gray125": "gray125",
    "gray0625": "gray0625",
    "darkhorizontal": "darkHorizontal",
    "darkvertical": "darkVertical",
    "darkdown": "darkDown",
    "darkup": "darkUp",
    "darkgrid": "darkGrid",
    "darktrellis": "darkTrellis",
    "lighthorizontal": "lightHorizontal",
    "lightvertical": "lightVertical",
    "lightdown": "lightDown",
    "lightup": "lightUp",
    "lightgrid": "lightGrid",
    "lighttrellis": "lightTrellis",
}

_BORDER_ALIASES = {
    "none": None,
    "thin": "thin",
    "medium": "medium",
    "dashed": "dashed",
    "dotted": "dotted",
    "thick": "thick",
    "double": "double",
    "hair": "hair",
    "mediumdashed": "mediumDashed",
    "medium_dashed": "mediumDashed",
    "dashdot": "dashDot",
    "dash_dot": "dashDot",
    "mediumdashdot": "dashDot",
    "medium_dash_dot": "dashDot",
    "dashdotdot": "dashDotDot",
    "dash_dot_dot": "dashDotDot",
    "mediumdashdotdot": "dashDotDot",
    "medium_dash_dot_dot": "dashDotDot",
    "slantdashdot": "slantDashDot",
    "slant_dash_dot": "slantDashDot",
}

_BORDER_NUMBERS = {
    None: None,
    0: None,
    1: "thin",
    2: "medium",
    3: "dashed",
    4: "dotted",
    5: "thick",
    6: "double",
    7: "hair",
    8: "mediumDashed",
    9: "dashDot",
    10: "dashDot",
    11: "dashDotDot",
    12: "dashDotDot",
    13: "slantDashDot",
}

_UNDERLINE_ALIASES = {
    "single": "single",
    "double": "double",
    "singleaccounting": "singleAccounting",
    "single_accounting": "singleAccounting",
    "doubleaccounting": "doubleAccounting",
    "double_accounting": "doubleAccounting",
}

_UNDERLINE_NUMBERS = {
    1: "single",
    2: "double",
    33: "singleAccounting",
    34: "doubleAccounting",
}

_HORIZONTAL_ALIASES = {
    "left": "left",
    "center": "center",
    "centre": "center",
    "centercontinuous": "centerContinuous",
    "center_continuous": "centerContinuous",
    "centeracross": "centerContinuous",
    "center_across": "centerContinuous",
    "right": "right",
    "fill": "fill",
    "justify": "justify",
    "distributed": "distributed",
}

_VERTICAL_ALIASES = {
    "top": "top",
    "center": "center",
    "centre": "center",
    "vcenter": "center",
    "bottom": "bottom",
    "justify": "justify",
    "vjustify": "justify",
    "distributed": "distributed",
    "vdistributed": "distributed",
}


def _normalize_pattern(pattern: Any) -> str | None:
    if pattern is None:
        return None
    if isinstance(pattern, bool):
        return "solid" if pattern else None
    if isinstance(pattern, int):
        if pattern not in _PATTERN_NUMBERS:
            raise ValueError(f"invalid fill pattern number: {pattern}")
        return _PATTERN_NUMBERS[pattern]
    if isinstance(pattern, str):
        key = pattern.replace(" ", "").replace("-", "").lower()
        if key in _PATTERN_NAMES:
            return _PATTERN_NAMES[key]
    raise ValueError(f"invalid fill pattern: {pattern!r}")


def _normalize_border_style(style: Any) -> str | None:
    if style is None:
        return None
    if isinstance(style, bool):
        return "thin" if style else None
    if isinstance(style, int):
        if style not in _BORDER_NUMBERS:
            raise ValueError(f"invalid border style number: {style}")
        return _BORDER_NUMBERS[style]
    if isinstance(style, str):
        key = style.replace(" ", "_").replace("-", "_").lower()
        if key in _BORDER_ALIASES:
            return _BORDER_ALIASES[key]
        key2 = style.replace(" ", "").replace("_", "").replace("-", "").lower()
        if key2 in _BORDER_ALIASES:
            return _BORDER_ALIASES[key2]
    raise ValueError(f"invalid border style: {style!r}")


def _normalize_underline(value: Any) -> str | None:
    if value is None or value is False:
        return None
    if value is True:
        return "single"
    if isinstance(value, int):
        if value in _UNDERLINE_NUMBERS:
            return _UNDERLINE_NUMBERS[value]
        raise ValueError(f"invalid underline style: {value!r}")
    if isinstance(value, str):
        key = value.replace(" ", "").replace("_", "").replace("-", "").lower()
        if key in ("none", ""):
            return None
        if key in _UNDERLINE_ALIASES:
            return _UNDERLINE_ALIASES[key]
    raise ValueError(f"invalid underline style: {value!r}")


def _normalize_horizontal(value: Any) -> str | None:
    if value is None:
        return None
    key = str(value).replace(" ", "").replace("_", "").replace("-", "").lower()
    if key in ("general", "none"):
        return None
    if key in _HORIZONTAL_ALIASES:
        return _HORIZONTAL_ALIASES[key]
    raise ValueError(f"invalid horizontal alignment: {value!r}")


def _normalize_vertical(value: Any) -> str | None:
    if value is None:
        return None
    key = str(value).replace(" ", "").replace("_", "").replace("-", "").lower()
    if key in ("bottom", "general", "none"):
        return None
    if key in _VERTICAL_ALIASES:
        return _VERTICAL_ALIASES[key]
    raise ValueError(f"invalid vertical alignment: {value!r}")


def _normalize_rotation(value: Any) -> int:
    if value is None:
        return 0
    if isinstance(value, bool) or not isinstance(value, (int, float)):
        raise ValueError(f"invalid text rotation: {value!r}")
    rotation = int(value)
    if rotation == 270 or rotation == 255:
        return 255
    if rotation < 0:
        if rotation < -90:
            raise ValueError("text rotation must be between -90 and 180 degrees")
        return 90 - rotation
    if rotation > 180:
        raise ValueError("text rotation must be between -90 and 180 degrees")
    return rotation


# ---------------------------------------------------------------------------
# openpyxl-style value objects
# ---------------------------------------------------------------------------


class Color:
    """An RGB color stored as an eight digit ``AARRGGBB`` string."""

    __slots__ = ("rgb", "type")

    def __init__(self, rgb: Any = None, type: str = "rgb") -> None:  # noqa: A002
        self.rgb = normalize_color(rgb) if rgb is not None else None
        self.type = type if self.rgb is not None else "auto"

    def __repr__(self) -> str:
        return f"Color(rgb={self.rgb!r})"

    def __eq__(self, other: object) -> bool:
        if isinstance(other, Color):
            return self.rgb == other.rgb
        if isinstance(other, str):
            return self.rgb == normalize_color(other)
        return NotImplemented

    def __hash__(self) -> int:
        return hash(self.rgb)

    def __str__(self) -> str:
        return self.rgb or ""

    def __bool__(self) -> bool:
        return self.rgb is not None


class Font:
    """Font description compatible with the common openpyxl ``Font`` options."""

    __slots__ = (
        "name",
        "size",
        "bold",
        "italic",
        "underline",
        "strike",
        "_color",
    )

    def __init__(
        self,
        name: str | None = None,
        size: float | None = None,
        bold: bool = False,
        italic: bool = False,
        underline: Any = None,
        strike: bool = False,
        color: Any = None,
        **kwargs: Any,
    ) -> None:
        if size is None and "sz" in kwargs:
            size = kwargs.pop("sz")
        if "strikethrough" in kwargs:
            strike = bool(kwargs.pop("strikethrough"))
        if underline is None and "u" in kwargs:
            underline = kwargs.pop("u")
        self.name = name
        self.size = float(size) if size is not None else None
        self.bold = bool(bold)
        self.italic = bool(italic)
        self.underline = _normalize_underline(underline)
        self.strike = bool(strike)
        self.color = color

    @property
    def color(self) -> "Color":
        return self._color

    @color.setter
    def color(self, value: Any) -> None:
        if isinstance(value, Color):
            self._color = value
        elif value is None:
            self._color = Color()
        else:
            self._color = Color(value)

    @property
    def sz(self) -> float | None:
        return self.size

    @sz.setter
    def sz(self, value: float | None) -> None:
        self.size = float(value) if value is not None else None

    @property
    def u(self) -> str | None:
        return self.underline

    @u.setter
    def u(self, value: Any) -> None:
        self.underline = _normalize_underline(value)

    @property
    def strikethrough(self) -> bool:
        return self.strike

    @strikethrough.setter
    def strikethrough(self, value: bool) -> None:
        self.strike = bool(value)

    def copy(self) -> "Font":
        return Font(
            name=self.name,
            size=self.size,
            bold=self.bold,
            italic=self.italic,
            underline=self.underline,
            strike=self.strike,
            color=self.color.rgb,
        )

    def to_spec(self) -> dict[str, Any]:
        return {
            "name": self.name,
            "size": self.size,
            "bold": self.bold,
            "italic": self.italic,
            "underline": self.underline,
            "strike": self.strike,
            "color": self.color.rgb,
        }

    def __repr__(self) -> str:
        return (
            f"Font(name={self.name!r}, size={self.size!r}, bold={self.bold!r}, "
            f"italic={self.italic!r}, underline={self.underline!r}, strike={self.strike!r}, "
            f"color={self.color.rgb!r})"
        )

    def __eq__(self, other: object) -> bool:
        return isinstance(other, Font) and self.to_spec() == other.to_spec()


class PatternFill:
    """Pattern fill compatible with openpyxl's ``PatternFill``."""

    __slots__ = ("patternType", "_fgColor", "_bgColor")

    def __init__(
        self,
        patternType: Any = None,
        fgColor: Any = None,
        bgColor: Any = None,
        fill_type: Any = None,
        start_color: Any = None,
        end_color: Any = None,
        fg_color: Any = None,
        bg_color: Any = None,
        **kwargs: Any,
    ) -> None:
        pattern = patternType if patternType is not None else fill_type
        fg = fgColor if fgColor is not None else (fg_color if fg_color is not None else start_color)
        bg = bgColor if bgColor is not None else (bg_color if bg_color is not None else end_color)
        self.patternType = _normalize_pattern(pattern)
        self.fgColor = fg
        self.bgColor = bg

    @property
    def fgColor(self) -> "Color":  # noqa: N802 - openpyxl spelling
        return self._fgColor

    @fgColor.setter
    def fgColor(self, value: Any) -> None:  # noqa: N802
        if isinstance(value, Color):
            self._fgColor = value
        elif value is None:
            self._fgColor = Color()
        else:
            self._fgColor = Color(value)

    @property
    def bgColor(self) -> "Color":  # noqa: N802
        return self._bgColor

    @bgColor.setter
    def bgColor(self, value: Any) -> None:  # noqa: N802
        if isinstance(value, Color):
            self._bgColor = value
        elif value is None:
            self._bgColor = Color()
        else:
            self._bgColor = Color(value)

    @property
    def fill_type(self) -> str | None:
        return self.patternType

    @fill_type.setter
    def fill_type(self, value: Any) -> None:
        self.patternType = _normalize_pattern(value)

    @property
    def pattern(self) -> str | None:
        return self.patternType

    @pattern.setter
    def pattern(self, value: Any) -> None:
        self.patternType = _normalize_pattern(value)

    @property
    def fg_color(self) -> Color:
        return self.fgColor

    @fg_color.setter
    def fg_color(self, value: Any) -> None:
        self.fgColor = Color(value) if value is not None else Color()

    @property
    def bg_color(self) -> Color:
        return self.bgColor

    @bg_color.setter
    def bg_color(self, value: Any) -> None:
        self.bgColor = Color(value) if value is not None else Color()

    @property
    def start_color(self) -> Color:
        return self.fgColor

    @property
    def end_color(self) -> Color:
        return self.bgColor

    def copy(self) -> "PatternFill":
        return PatternFill(
            patternType=self.patternType,
            fgColor=self.fgColor.rgb,
            bgColor=self.bgColor.rgb,
        )

    def to_spec(self) -> dict[str, Any]:
        pattern = self.patternType
        fg = self.fgColor.rgb
        bg = self.bgColor.rgb
        if pattern is None and (fg or bg):
            pattern = "solid"
        if pattern == "solid":
            primary = fg or bg
            return {"pattern": "solid", "fg_color": primary, "bg_color": None}
        return {"pattern": pattern, "fg_color": fg, "bg_color": bg}

    def __repr__(self) -> str:
        return (
            f"PatternFill(patternType={self.patternType!r}, fgColor={self.fgColor.rgb!r}, "
            f"bgColor={self.bgColor.rgb!r})"
        )

    def __eq__(self, other: object) -> bool:
        return isinstance(other, PatternFill) and self.to_spec() == other.to_spec()


class Side:
    """One side of a cell border."""

    __slots__ = ("style", "_color")

    def __init__(self, style: Any = None, color: Any = None) -> None:
        self.style = _normalize_border_style(style)
        self.color = color

    @property
    def color(self) -> "Color":
        return self._color

    @color.setter
    def color(self, value: Any) -> None:
        if isinstance(value, Color):
            self._color = value
        elif value is None:
            self._color = Color()
        else:
            self._color = Color(value)

    def copy(self) -> "Side":
        return Side(style=self.style, color=self.color.rgb)

    def to_spec(self) -> dict[str, Any]:
        return {"style": self.style, "color": self.color.rgb}

    def __repr__(self) -> str:
        return f"Side(style={self.style!r}, color={self.color.rgb!r})"

    def __eq__(self, other: object) -> bool:
        return isinstance(other, Side) and self.to_spec() == other.to_spec()


class Border:
    """Cell border made of up to five :class:`Side` objects."""

    __slots__ = ("left", "right", "top", "bottom", "diagonal")

    def __init__(
        self,
        left: Side | None = None,
        right: Side | None = None,
        top: Side | None = None,
        bottom: Side | None = None,
        diagonal: Side | None = None,
        **kwargs: Any,
    ) -> None:
        self.left = self._coerce_side(left)
        self.right = self._coerce_side(right)
        self.top = self._coerce_side(top)
        self.bottom = self._coerce_side(bottom)
        self.diagonal = self._coerce_side(diagonal)

    @staticmethod
    def _coerce_side(value: Any) -> Side:
        if value is None:
            return Side()
        if isinstance(value, Side):
            return value
        if isinstance(value, Mapping):
            return Side(**value)
        raise TypeError("border sides must be Side instances, mappings or None")

    def copy(self) -> "Border":
        return Border(
            left=self.left.copy(),
            right=self.right.copy(),
            top=self.top.copy(),
            bottom=self.bottom.copy(),
            diagonal=self.diagonal.copy(),
        )

    def to_spec(self) -> dict[str, Any]:
        return {
            "left": self.left.to_spec(),
            "right": self.right.to_spec(),
            "top": self.top.to_spec(),
            "bottom": self.bottom.to_spec(),
            "diagonal": self.diagonal.to_spec(),
        }

    def __repr__(self) -> str:
        return (
            f"Border(left={self.left!r}, right={self.right!r}, top={self.top!r}, "
            f"bottom={self.bottom!r}, diagonal={self.diagonal!r})"
        )

    def __eq__(self, other: object) -> bool:
        return isinstance(other, Border) and self.to_spec() == other.to_spec()


class Alignment:
    """Cell alignment options."""

    __slots__ = (
        "horizontal",
        "vertical",
        "wrap_text",
        "text_rotation",
        "indent",
        "shrink_to_fit",
        "stacked",
    )

    def __init__(
        self,
        horizontal: Any = None,
        vertical: Any = None,
        wrap_text: bool = False,
        text_rotation: int = 0,
        indent: int = 0,
        shrink_to_fit: bool = False,
        **kwargs: Any,
    ) -> None:
        if "wrapText" in kwargs:
            wrap_text = bool(kwargs.pop("wrapText"))
        if "rotation" in kwargs:
            text_rotation = kwargs.pop("rotation")
        if "shrinkToFit" in kwargs:
            shrink_to_fit = bool(kwargs.pop("shrinkToFit"))
        self.horizontal = _normalize_horizontal(horizontal)
        self.vertical = _normalize_vertical(vertical)
        self.wrap_text = bool(wrap_text)
        rotation = _normalize_rotation(text_rotation)
        self.stacked = rotation == 255
        self.text_rotation = 0 if self.stacked else rotation
        indent_value = 0 if indent is None else int(indent)
        if not 0 <= indent_value <= 250:
            raise ValueError("indent must be between 0 and 250")
        self.indent = indent_value
        self.shrink_to_fit = bool(shrink_to_fit)

    @property
    def wrapText(self) -> bool:  # noqa: N802 - openpyxl spelling
        return self.wrap_text

    @wrapText.setter
    def wrapText(self, value: bool) -> None:  # noqa: N802
        self.wrap_text = bool(value)

    @property
    def shrinkToFit(self) -> bool:  # noqa: N802
        return self.shrink_to_fit

    @shrinkToFit.setter
    def shrinkToFit(self, value: bool) -> None:  # noqa: N802
        self.shrink_to_fit = bool(value)

    @property
    def rotation(self) -> int:
        return 255 if self.stacked else self.text_rotation

    @rotation.setter
    def rotation(self, value: int) -> None:
        rotation = _normalize_rotation(value)
        self.stacked = rotation == 255
        self.text_rotation = 0 if self.stacked else rotation

    def copy(self) -> "Alignment":
        clone = Alignment(
            horizontal=self.horizontal,
            vertical=self.vertical,
            wrap_text=self.wrap_text,
            text_rotation=self.rotation,
            indent=self.indent,
            shrink_to_fit=self.shrink_to_fit,
        )
        return clone

    def to_spec(self) -> dict[str, Any]:
        return {
            "horizontal": self.horizontal,
            "vertical": self.vertical,
            "wrap": self.wrap_text,
            "rotation": 255 if self.stacked else self.text_rotation,
            "indent": self.indent,
            "shrink": self.shrink_to_fit,
        }

    def __repr__(self) -> str:
        return (
            f"Alignment(horizontal={self.horizontal!r}, vertical={self.vertical!r}, "
            f"wrap_text={self.wrap_text!r}, text_rotation={self.text_rotation!r}, "
            f"indent={self.indent!r}, shrink_to_fit={self.shrink_to_fit!r})"
        )

    def __eq__(self, other: object) -> bool:
        return isinstance(other, Alignment) and self.to_spec() == other.to_spec()


class Protection:
    """Cell protection flags."""

    __slots__ = ("locked", "hidden")

    def __init__(self, locked: bool = True, hidden: bool = False) -> None:
        self.locked = bool(locked)
        self.hidden = bool(hidden)

    def copy(self) -> "Protection":
        return Protection(locked=self.locked, hidden=self.hidden)

    def to_spec(self) -> dict[str, Any]:
        return {"locked": self.locked, "hidden": self.hidden}

    def __repr__(self) -> str:
        return f"Protection(locked={self.locked!r}, hidden={self.hidden!r})"

    def __eq__(self, other: object) -> bool:
        return isinstance(other, Protection) and self.to_spec() == other.to_spec()


def _default_spec() -> dict[str, Any]:
    return {
        "font": Font().to_spec(),
        "fill": PatternFill().to_spec(),
        "border": Border().to_spec(),
        "alignment": Alignment().to_spec(),
        "protection": Protection().to_spec(),
        "number_format": "General",
    }


DEFAULT_STYLE_SPEC: dict[str, Any] = _default_spec()


def spec_key(spec: Mapping[str, Any]) -> str:
    """Return a stable JSON cache key for a canonical style spec."""
    return json.dumps(spec, sort_keys=True, separators=(",", ":"), ensure_ascii=False)


def is_default_spec(spec: Mapping[str, Any]) -> bool:
    """Whether a canonical style spec is visually identical to the default style."""
    return spec_key(spec) == spec_key(DEFAULT_STYLE_SPEC)


class StyleBundle:
    """A complete set of openpyxl-style style objects for one cell."""

    __slots__ = ("font", "fill", "border", "alignment", "protection", "number_format")

    def __init__(
        self,
        font: Font | None = None,
        fill: PatternFill | None = None,
        border: Border | None = None,
        alignment: Alignment | None = None,
        protection: Protection | None = None,
        number_format: str = "General",
    ) -> None:
        self.font = font if font is not None else Font()
        self.fill = fill if fill is not None else PatternFill()
        self.border = border if border is not None else Border()
        self.alignment = alignment if alignment is not None else Alignment()
        self.protection = protection if protection is not None else Protection()
        self.number_format = number_format

    def copy(self) -> "StyleBundle":
        return StyleBundle(
            font=self.font.copy(),
            fill=self.fill.copy(),
            border=self.border.copy(),
            alignment=self.alignment.copy(),
            protection=self.protection.copy(),
            number_format=self.number_format,
        )

    def to_spec(self) -> dict[str, Any]:
        return {
            "font": self.font.to_spec(),
            "fill": self.fill.to_spec(),
            "border": self.border.to_spec(),
            "alignment": self.alignment.to_spec(),
            "protection": self.protection.to_spec(),
            "number_format": self.number_format or "General",
        }


def style_from_spec(spec: Mapping[str, Any] | None) -> StyleBundle:
    """Build fresh style objects from a canonical style spec."""
    data = copy.deepcopy(DEFAULT_STYLE_SPEC)
    if spec:
        for section in ("font", "fill", "border", "alignment", "protection"):
            if section in spec and spec[section] is not None:
                data[section].update(spec[section])
        if "number_format" in spec and spec["number_format"]:
            data["number_format"] = spec["number_format"]

    font = Font(**data["font"])

    fill_data = data["fill"]
    pattern = _normalize_pattern(fill_data.get("pattern"))
    fg = fill_data.get("fg_color")
    bg = fill_data.get("bg_color")
    if pattern == "solid":
        bg = None
    fill = PatternFill(patternType=pattern, fgColor=fg, bgColor=bg)

    border_data = data["border"]
    sides = {
        name: Side(style=border_data[name].get("style"), color=border_data[name].get("color"))
        for name in ("left", "right", "top", "bottom", "diagonal")
        if isinstance(border_data.get(name), Mapping)
    }
    border = Border(**sides)

    alignment_data = data["alignment"]
    rotation = alignment_data.get("rotation", 0)
    if rotation == 0 and alignment_data.get("stacked"):
        rotation = 0
    alignment = Alignment(
        horizontal=alignment_data.get("horizontal"),
        vertical=alignment_data.get("vertical"),
        wrap_text=alignment_data.get("wrap", False),
        text_rotation=rotation,
        indent=alignment_data.get("indent", 0) or 0,
        shrink_to_fit=alignment_data.get("shrink", False),
    )
    if alignment_data.get("stacked"):
        alignment.stacked = True
    protection = Protection(
        locked=data["protection"].get("locked", True),
        hidden=data["protection"].get("hidden", False),
    )
    return StyleBundle(
        font=font,
        fill=fill,
        border=border,
        alignment=alignment,
        protection=protection,
        number_format=data.get("number_format") or "General",
    )


# ---------------------------------------------------------------------------
# xlsxwriter-style Format
# ---------------------------------------------------------------------------


class Format:
    """A reusable cell format with xlsxwriter-style chainable setters."""

    __slots__ = (
        "font",
        "fill",
        "border",
        "alignment",
        "protection",
        "num_format",
        "_pattern",
        "_bg_color",
        "_fg_color",
        "_version",
        "_cache",
    )

    def __init__(self, properties: Mapping[str, Any] | None = None, **kwargs: Any) -> None:
        self.font = Font()
        self.fill = PatternFill()
        self.border = Border()
        self.alignment = Alignment()
        self.protection = Protection()
        self.num_format = "General"
        self._pattern: str | None = None
        self._bg_color: str | None = None
        self._fg_color: str | None = None
        self._version = 0
        self._cache: tuple[dict[str, Any], str] | None = None
        if properties:
            if not isinstance(properties, Mapping):
                raise TypeError("format properties must be a mapping")
            if self._looks_like_canonical_spec(properties):
                self._load_canonical_spec(properties)
            else:
                self._apply(properties)
        if kwargs:
            self._apply(kwargs)

    @staticmethod
    def _looks_like_canonical_spec(properties: Mapping[str, Any]) -> bool:
        if any(
            isinstance(properties.get(section), Mapping)
            for section in ("font", "fill", "border", "alignment", "protection")
        ):
            return True
        return "number_format" in properties and not (
            set(properties) - {"font", "fill", "border", "alignment", "protection", "number_format"}
        )

    def _load_canonical_spec(self, spec: Mapping[str, Any]) -> None:
        bundle = style_from_spec(spec)
        self.font = bundle.font
        self.fill = bundle.fill
        self.border = bundle.border
        self.alignment = bundle.alignment
        self.protection = bundle.protection
        self.num_format = bundle.number_format
        # Keep xlsxwriter-style colour bookkeeping roughly in sync for copies.
        if self.fill.patternType == "solid":
            self._pattern = "solid"
            self._bg_color = None
            self._fg_color = self.fill.fgColor.rgb
        self._touch()

    # ----- internal helpers -----

    def _touch(self) -> None:
        self._version += 1
        self._cache = None

    def _sync_fill(self) -> None:
        pattern = self._pattern
        if pattern is None and (self._bg_color is not None or self._fg_color is not None):
            pattern = "solid"
        if pattern == "solid":
            primary = self._bg_color or self._fg_color
            self.fill = PatternFill(patternType="solid", fgColor=primary)
        else:
            fg = self._fg_color
            bg = self._bg_color
            # For patterned fills xlsxwriter's bg_color is the background and
            # fg_color is the pattern colour.  Without a pattern, fg_color is
            # treated as a solid fill colour.
            if pattern is None and fg is not None:
                self.fill = PatternFill(patternType="solid", fgColor=fg)
            else:
                self.fill = PatternFill(patternType=pattern, fgColor=fg, bgColor=bg)

    def _apply(self, props: Mapping[str, Any]) -> None:
        for key, value in props.items():
            if value is None:
                continue
            if key == "bold":
                self.font.bold = bool(value)
            elif key == "italic":
                self.font.italic = bool(value)
            elif key == "underline":
                self.font.underline = _normalize_underline(value)
            elif key == "font_color":
                self.font.color = Color(value)
            elif key == "font_name":
                self.font.name = str(value)
            elif key == "font_size":
                self.font.size = float(value)
            elif key in ("font_strikeout", "font_strikethrough", "strike"):
                self.font.strike = bool(value)
            elif key == "num_format":
                self.num_format = str(value)
            elif key == "bg_color":
                self.set_bg_color(value)
                continue
            elif key == "fg_color":
                self.set_fg_color(value)
                continue
            elif key == "pattern":
                self.set_pattern(value)
                continue
            elif key == "align":
                self.alignment.horizontal = _normalize_horizontal(value)
            elif key == "valign":
                self.alignment.vertical = _normalize_vertical(value)
            elif key in ("text_wrap", "text-wrap"):
                self.alignment.wrap_text = bool(value)
            elif key == "rotation":
                self.set_rotation(value)
                continue
            elif key == "indent":
                self.alignment.indent = int(value)
            elif key == "shrink":
                self.alignment.shrink_to_fit = bool(value)
            elif key in ("border", "top", "bottom", "left", "right", "diagonal"):
                style = _normalize_border_style(value)
                if key == "border":
                    for side_name in ("left", "right", "top", "bottom"):
                        setattr(self.border, side_name, Side(style=style))
                else:
                    old = getattr(self.border, key)
                    setattr(self.border, key, Side(style=style, color=old.color.rgb))
            elif key in (
                "border_color",
                "top_color",
                "bottom_color",
                "left_color",
                "right_color",
                "diagonal_color",
            ):
                color = normalize_color(value)
                if key == "border_color":
                    for side_name in ("left", "right", "top", "bottom"):
                        old = getattr(self.border, side_name)
                        setattr(self.border, side_name, Side(style=old.style, color=color))
                else:
                    side_name = key[: -len("_color")]
                    if side_name == "diagonal":
                        old = self.border.diagonal
                        self.border.diagonal = Side(style=old.style, color=color)
                    else:
                        old = getattr(self.border, side_name)
                        setattr(self.border, side_name, Side(style=old.style, color=color))
            elif key == "locked":
                self.protection.locked = bool(value)
            elif key == "hidden":
                self.protection.hidden = bool(value)
            elif key in ("center_across", "center_across_text"):
                if value:
                    self.alignment.horizontal = "centerContinuous"
            elif key in ("font_outline", "font_shadow", "font_family", "font_charset", "font_scheme"):
                # Accepted for xlsxwriter compatibility; not persisted.
                continue
            else:
                raise ValueError(f"unsupported format property: {key!r}")
        self._touch()

    # ----- chainable setters -----

    def set_bold(self, enable: bool = True) -> "Format":
        self.font.bold = bool(enable)
        self._touch()
        return self

    def set_italic(self, enable: bool = True) -> "Format":
        self.font.italic = bool(enable)
        self._touch()
        return self

    def set_underline(self, style: Any = "single") -> "Format":
        self.font.underline = _normalize_underline(style)
        self._touch()
        return self

    def set_font_color(self, color: Any) -> "Format":
        self.font.color = Color(color)
        self._touch()
        return self

    def set_font_name(self, name: str) -> "Format":
        self.font.name = str(name)
        self._touch()
        return self

    def set_font_size(self, size: float) -> "Format":
        self.font.size = float(size)
        self._touch()
        return self

    def set_font_strikethrough(self, enable: bool = True) -> "Format":
        self.font.strike = bool(enable)
        self._touch()
        return self

    def set_num_format(self, num_format: str) -> "Format":
        self.num_format = str(num_format)
        self._touch()
        return self

    def set_pattern(self, pattern: Any = 1) -> "Format":
        self._pattern = _normalize_pattern(pattern)
        self._sync_fill()
        self._touch()
        return self

    def set_bg_color(self, color: Any) -> "Format":
        self._bg_color = normalize_color(color)
        self._sync_fill()
        self._touch()
        return self

    def set_fg_color(self, color: Any) -> "Format":
        self._fg_color = normalize_color(color)
        self._sync_fill()
        self._touch()
        return self

    def set_border(self, style: Any = 1) -> "Format":
        normalized = _normalize_border_style(style)
        for side_name in ("left", "right", "top", "bottom"):
            old = getattr(self.border, side_name)
            setattr(self.border, side_name, Side(style=normalized, color=old.color.rgb))
        self._touch()
        return self

    def set_border_color(self, color: Any) -> "Format":
        normalized = normalize_color(color)
        for side_name in ("left", "right", "top", "bottom"):
            old = getattr(self.border, side_name)
            setattr(self.border, side_name, Side(style=old.style, color=normalized))
        self._touch()
        return self

    def _set_side(self, name: str, style: Any = None, color: Any = None) -> "Format":
        old = getattr(self.border, name)
        new_style = _normalize_border_style(style) if style is not None else old.style
        new_color = normalize_color(color) if color is not None else old.color.rgb
        setattr(self.border, name, Side(style=new_style, color=new_color))
        self._touch()
        return self

    def set_border_top(self, style: Any = 1) -> "Format":
        return self._set_side("top", style=style)

    def set_border_bottom(self, style: Any = 1) -> "Format":
        return self._set_side("bottom", style=style)

    def set_border_left(self, style: Any = 1) -> "Format":
        return self._set_side("left", style=style)

    def set_border_right(self, style: Any = 1) -> "Format":
        return self._set_side("right", style=style)

    def set_border_top_color(self, color: Any) -> "Format":
        return self._set_side("top", color=color)

    def set_border_bottom_color(self, color: Any) -> "Format":
        return self._set_side("bottom", color=color)

    def set_border_left_color(self, color: Any) -> "Format":
        return self._set_side("left", color=color)

    def set_border_right_color(self, color: Any) -> "Format":
        return self._set_side("right", color=color)

    def set_align(self, align: Any) -> "Format":
        self.alignment.horizontal = _normalize_horizontal(align)
        self._touch()
        return self

    def set_valign(self, align: Any) -> "Format":
        self.alignment.vertical = _normalize_vertical(align)
        self._touch()
        return self

    def set_text_wrap(self, enable: bool = True) -> "Format":
        self.alignment.wrap_text = bool(enable)
        self._touch()
        return self

    def set_rotation(self, rotation: int) -> "Format":
        normalized = _normalize_rotation(rotation)
        self.alignment.stacked = normalized == 255
        self.alignment.text_rotation = 0 if normalized == 255 else normalized
        self._touch()
        return self

    def set_indent(self, indent: int) -> "Format":
        value = int(indent)
        if not 0 <= value <= 250:
            raise ValueError("indent must be between 0 and 250")
        self.alignment.indent = value
        self._touch()
        return self

    def set_shrink(self, enable: bool = True) -> "Format":
        self.alignment.shrink_to_fit = bool(enable)
        self._touch()
        return self

    def set_locked(self, enable: bool = True) -> "Format":
        self.protection.locked = bool(enable)
        self._touch()
        return self

    def set_unlocked(self) -> "Format":
        self.protection.locked = False
        self._touch()
        return self

    def set_hidden(self, enable: bool = True) -> "Format":
        self.protection.hidden = bool(enable)
        self._touch()
        return self

    # ----- conversion -----

    def to_spec(self) -> dict[str, Any]:
        cached = self._cache
        if cached is not None and cached[0] is not None:
            return cached[0]
        spec = {
            "font": self.font.to_spec(),
            "fill": self.fill.to_spec(),
            "border": self.border.to_spec(),
            "alignment": self.alignment.to_spec(),
            "protection": self.protection.to_spec(),
            "number_format": self.num_format or "General",
        }
        self._cache = (spec, spec_key(spec))
        return spec

    def key(self) -> str:
        spec = self.to_spec()
        cached = self._cache
        assert cached is not None
        return cached[1]

    def copy(self) -> "Format":
        clone = Format()
        clone.font = self.font.copy()
        clone.fill = self.fill.copy()
        clone.border = self.border.copy()
        clone.alignment = self.alignment.copy()
        clone.protection = self.protection.copy()
        clone.num_format = self.num_format
        clone._pattern = self._pattern
        clone._bg_color = self._bg_color
        clone._fg_color = self._fg_color
        clone._touch()
        return clone

    # ----- convenience attribute access (xlsxwriter style) -----

    @property
    def bold(self) -> bool:
        return self.font.bold

    @property
    def italic(self) -> bool:
        return self.font.italic

    @property
    def underline(self) -> str | None:
        return self.font.underline

    @property
    def font_color(self) -> str | None:
        return self.font.color.rgb

    @property
    def font_name(self) -> str | None:
        return self.font.name

    @property
    def font_size(self) -> float | None:
        return self.font.size

    @property
    def bg_color(self) -> str | None:
        return self._bg_color

    @property
    def fg_color(self) -> str | None:
        return self._fg_color

    @property
    def pattern(self) -> str | None:
        return self._pattern

    @property
    def align(self) -> str | None:
        return self.alignment.horizontal

    @property
    def valign(self) -> str | None:
        return self.alignment.vertical

    @property
    def text_wrap(self) -> bool:
        return self.alignment.wrap_text

    @property
    def rotation(self) -> int:
        return self.alignment.rotation

    @property
    def locked(self) -> bool:
        return self.protection.locked

    def __repr__(self) -> str:
        return f"Format(num_format={self.num_format!r}, bold={self.font.bold!r})"


def coerce_format_spec(value: Any) -> dict[str, Any] | None:
    """Convert a Format, StyleBundle, mapping or spec into a canonical spec."""
    if value is None:
        return None
    if isinstance(value, Format):
        return value.to_spec()
    if isinstance(value, StyleBundle):
        return value.to_spec()
    if isinstance(value, Mapping):
        # A canonical spec has nested sections; otherwise treat it as
        # xlsxwriter properties.
        if any(section in value for section in ("font", "fill", "border", "alignment", "protection")):
            return copy.deepcopy(dict(value))
        return Format(value).to_spec()
    raise TypeError(f"expected a Format, mapping or None, got {type(value).__name__}")
