"""Unit tests for Format, openpyxl-style style objects and canonical specs."""

from __future__ import annotations

import pytest

from ropenpyxl.styles import (
    DEFAULT_STYLE_SPEC,
    Alignment,
    Border,
    Color,
    Font,
    Format,
    PatternFill,
    Protection,
    Side,
    StyleBundle,
    coerce_format_spec,
    is_default_spec,
    spec_key,
    style_from_spec,
)


def _dig(spec: dict, path: tuple[str, ...]):
    value = spec
    for key in path:
        value = value[key]
    return value


# ---------------------------------------------------------------------------
# Format property mapping
# ---------------------------------------------------------------------------

_PROPERTY_CASES = [
    ({"bold": True}, ("font", "bold"), True),
    ({"italic": True}, ("font", "italic"), True),
    ({"underline": True}, ("font", "underline"), "single"),
    ({"underline": "double"}, ("font", "underline"), "double"),
    ({"underline": 33}, ("font", "underline"), "singleAccounting"),
    ({"underline": 34}, ("font", "underline"), "doubleAccounting"),
    ({"font_color": "#ff0000"}, ("font", "color"), "FFFF0000"),
    ({"font_color": "blue"}, ("font", "color"), "FF0000FF"),
    ({"font_name": "Arial"}, ("font", "name"), "Arial"),
    ({"font_size": 14}, ("font", "size"), 14.0),
    ({"font_strikeout": True}, ("font", "strike"), True),
    ({"num_format": "#,##0.00"}, ("number_format",), "#,##0.00"),
    ({"bg_color": "#FFFF00"}, ("fill", "pattern"), "solid"),
    ({"bg_color": "#FFFF00"}, ("fill", "fg_color"), "FFFFFF00"),
    ({"bg_color": "#FFFF00"}, ("fill", "bg_color"), None),
    ({"fg_color": "#00FF00"}, ("fill", "pattern"), "solid"),
    ({"fg_color": "#00FF00"}, ("fill", "fg_color"), "FF00FF00"),
    ({"pattern": 1, "bg_color": "blue"}, ("fill", "pattern"), "solid"),
    ({"pattern": 1, "bg_color": "blue"}, ("fill", "fg_color"), "FF0000FF"),
    ({"pattern": "darkGrid", "bg_color": "red", "fg_color": "white"}, ("fill", "pattern"), "darkGrid"),
    ({"pattern": "darkGrid", "bg_color": "red", "fg_color": "white"}, ("fill", "fg_color"), "FFFFFFFF"),
    ({"pattern": "darkGrid", "bg_color": "red", "fg_color": "white"}, ("fill", "bg_color"), "FFFF0000"),
    ({"align": "left"}, ("alignment", "horizontal"), "left"),
    ({"align": "center"}, ("alignment", "horizontal"), "center"),
    ({"align": "center_across"}, ("alignment", "horizontal"), "centerContinuous"),
    ({"align": "justify"}, ("alignment", "horizontal"), "justify"),
    ({"valign": "top"}, ("alignment", "vertical"), "top"),
    ({"valign": "vcenter"}, ("alignment", "vertical"), "center"),
    ({"valign": "vjustify"}, ("alignment", "vertical"), "justify"),
    ({"text_wrap": True}, ("alignment", "wrap"), True),
    ({"rotation": 45}, ("alignment", "rotation"), 45),
    ({"rotation": -45}, ("alignment", "rotation"), 135),
    ({"rotation": 270}, ("alignment", "rotation"), 255),
    ({"indent": 3}, ("alignment", "indent"), 3),
    ({"shrink": True}, ("alignment", "shrink"), True),
    ({"border": 1}, ("border", "left", "style"), "thin"),
    ({"border": 1}, ("border", "right", "style"), "thin"),
    ({"border": 1}, ("border", "top", "style"), "thin"),
    ({"border": 1}, ("border", "bottom", "style"), "thin"),
    ({"border": 2}, ("border", "left", "style"), "medium"),
    ({"top": 6}, ("border", "top", "style"), "double"),
    ({"bottom": "dotted"}, ("border", "bottom", "style"), "dotted"),
    ({"left": "dashed", "right": "thick"}, ("border", "left", "style"), "dashed"),
    ({"right": "thick"}, ("border", "right", "style"), "thick"),
    ({"border": 1, "border_color": "red"}, ("border", "top", "color"), "FFFF0000"),
    ({"border": 1, "top_color": "blue"}, ("border", "top", "color"), "FF0000FF"),
    ({"left": 1, "left_color": "green"}, ("border", "left", "color"), "FF008000"),
    ({"locked": False}, ("protection", "locked"), False),
    ({"locked": True}, ("protection", "locked"), True),
    ({"hidden": True}, ("protection", "hidden"), True),
]


@pytest.mark.parametrize(("props", "path", "expected"), _PROPERTY_CASES)
def test_format_property_mapping(props: dict, path: tuple[str, ...], expected) -> None:
    spec = Format(props).to_spec()
    assert _dig(spec, path) == expected


def test_format_ignores_none_properties() -> None:
    spec = Format({"bold": None, "bg_color": None, "border": None}).to_spec()
    assert spec_key(spec) == spec_key(DEFAULT_STYLE_SPEC)


def test_format_explicit_zero_values_are_applied() -> None:
    fmt = Format({"indent": 0, "rotation": 0, "font_size": 0})
    assert fmt.to_spec()["alignment"]["rotation"] == 0
    assert fmt.to_spec()["font"]["size"] == 0.0


def test_format_accepts_kwargs() -> None:
    fmt = Format(bold=True, italic=True, num_format="0.00")
    assert fmt.bold and fmt.italic
    assert fmt.num_format == "0.00"


def test_format_unsupported_property_raises() -> None:
    with pytest.raises(ValueError, match="unsupported format property"):
        Format({"definitely_not_a_property": True})


def test_format_requires_mapping() -> None:
    with pytest.raises(TypeError):
        Format(["not", "a", "mapping"])  # type: ignore[arg-type]


@pytest.mark.parametrize(
    ("props", "message"),
    [
        ({"border": 99}, "invalid border style"),
        ({"border": "wavy"}, "invalid border style"),
        ({"pattern": 99}, "invalid fill pattern"),
        ({"pattern": "zigzag"}, "invalid fill pattern"),
        ({"align": "middle"}, "invalid horizontal alignment"),
        ({"valign": "middle"}, "invalid vertical alignment"),
        ({"rotation": 200}, "text rotation"),
        ({"rotation": -91}, "text rotation"),
        ({"underline": "squiggly"}, "invalid underline style"),
    ],
)
def test_format_rejects_invalid_property_values(props: dict, message: str) -> None:
    with pytest.raises(ValueError, match=message):
        Format(props)


@pytest.mark.parametrize(
    ("method", "args"),
    [
        ("set_border", (99,)),
        ("set_border", ("wavy",)),
        ("set_pattern", (99,)),
        ("set_pattern", ("zigzag",)),
        ("set_align", ("middle",)),
        ("set_valign", ("middle",)),
        ("set_rotation", (200,)),
        ("set_indent", (-1,)),
        ("set_indent", (251,)),
        ("set_underline", ("squiggly",)),
    ],
)
def test_format_setters_reject_invalid_values(method: str, args: tuple) -> None:
    with pytest.raises(ValueError):
        getattr(Format(), method)(*args)


@pytest.mark.parametrize(
    ("method", "args", "path", "expected"),
    [
        ("set_bold", (), ("font", "bold"), True),
        ("set_italic", (), ("font", "italic"), True),
        ("set_underline", ("double",), ("font", "underline"), "double"),
        ("set_font_color", ("#123456",), ("font", "color"), "FF123456"),
        ("set_font_name", ("Georgia",), ("font", "name"), "Georgia"),
        ("set_font_size", (16,), ("font", "size"), 16.0),
        ("set_font_strikethrough", (), ("font", "strike"), True),
        ("set_num_format", ("0.000",), ("number_format",), "0.000"),
        ("set_bg_color", ("yellow",), ("fill", "fg_color"), "FFFFFF00"),
        ("set_fg_color", ("cyan",), ("fill", "fg_color"), "FF00FFFF"),
        ("set_pattern", (1,), ("fill", "pattern"), "solid"),
        ("set_border", (1,), ("border", "bottom", "style"), "thin"),
        ("set_border_color", ("red",), ("border", "top", "color"), "FFFF0000"),
        ("set_border_top", (2,), ("border", "top", "style"), "medium"),
        ("set_border_bottom", ("double",), ("border", "bottom", "style"), "double"),
        ("set_border_left", (5,), ("border", "left", "style"), "thick"),
        ("set_border_right", (4,), ("border", "right", "style"), "dotted"),
        ("set_border_top_color", ("blue",), ("border", "top", "color"), "FF0000FF"),
        ("set_border_bottom_color", ("blue",), ("border", "bottom", "color"), "FF0000FF"),
        ("set_border_left_color", ("blue",), ("border", "left", "color"), "FF0000FF"),
        ("set_border_right_color", ("blue",), ("border", "right", "color"), "FF0000FF"),
        ("set_align", ("center",), ("alignment", "horizontal"), "center"),
        ("set_valign", ("top",), ("alignment", "vertical"), "top"),
        ("set_text_wrap", (), ("alignment", "wrap"), True),
        ("set_rotation", (30,), ("alignment", "rotation"), 30),
        ("set_rotation", (255,), ("alignment", "rotation"), 255),
        ("set_indent", (2,), ("alignment", "indent"), 2),
        ("set_shrink", (), ("alignment", "shrink"), True),
        ("set_locked", (False,), ("protection", "locked"), False),
        ("set_unlocked", (), ("protection", "locked"), False),
        ("set_hidden", (), ("protection", "hidden"), True),
    ],
)
def test_format_chainable_setters(method: str, args: tuple, path: tuple[str, ...], expected) -> None:
    fmt = Format()
    result = getattr(fmt, method)(*args)
    assert result is fmt
    assert _dig(fmt.to_spec(), path) == expected


def test_set_bold_false_turns_off_bold() -> None:
    fmt = Format({"bold": True})
    fmt.set_bold(False)
    assert fmt.bold is False
    assert fmt.to_spec()["font"]["bold"] is False


def test_border_side_setters_preserve_existing_color() -> None:
    fmt = Format({"left": 1, "left_color": "red"})
    fmt.set_border_left("thick")
    left = fmt.to_spec()["border"]["left"]
    assert left == {"style": "thick", "color": "FFFF0000"}


def test_border_color_setter_preserves_styles() -> None:
    fmt = Format({"border": 1})
    fmt.set_border_color("blue")
    border = fmt.to_spec()["border"]
    assert all(border[name]["style"] == "thin" for name in ("left", "right", "top", "bottom"))
    assert all(border[name]["color"] == "FF0000FF" for name in ("left", "right", "top", "bottom"))


def test_format_spec_cache_invalidation() -> None:
    fmt = Format({"bold": True})
    first = fmt.to_spec()
    first_key = fmt.key()
    assert first_key == spec_key(first)
    fmt.set_italic()
    second = fmt.to_spec()
    assert second is not first
    assert fmt.key() != first_key
    assert second["font"]["bold"] is True
    assert second["font"]["italic"] is True
    assert first["font"]["italic"] is False


def test_equal_formats_have_equal_keys() -> None:
    left = Format({"bold": True, "bg_color": "#ff0000", "border": 1})
    right = Format({"bold": True, "bg_color": "red", "border": "thin"})
    assert left.key() == right.key()
    assert left.to_spec() == right.to_spec()


def test_format_copy_is_independent() -> None:
    fmt = Format({"bold": True, "bg_color": "yellow", "border": 1, "align": "center"})
    fmt.set_rotation(255)
    clone = fmt.copy()
    assert clone.key() == fmt.key()
    clone.set_italic().set_font_color("red").set_align("right")
    assert fmt.italic is False
    assert fmt.font_color is None
    assert fmt.align == "center"
    assert clone.italic is True
    assert clone.key() != fmt.key()


def test_format_attribute_properties() -> None:
    fmt = Format(
        {
            "bold": True,
            "italic": True,
            "underline": "double",
            "font_color": "red",
            "font_name": "Arial",
            "font_size": 12,
            "bg_color": "yellow",
            "pattern": 1,
            "align": "center",
            "valign": "top",
            "text_wrap": True,
            "rotation": 45,
            "locked": False,
        }
    )
    assert fmt.bold is True
    assert fmt.italic is True
    assert fmt.underline == "double"
    assert fmt.font_color == "FFFF0000"
    assert fmt.font_name == "Arial"
    assert fmt.font_size == 12.0
    assert fmt.bg_color == "FFFFFF00"
    assert fmt.pattern == "solid"
    assert fmt.align == "center"
    assert fmt.valign == "top"
    assert fmt.text_wrap is True
    assert fmt.rotation == 45
    assert fmt.locked is False
    assert "Format(" in repr(fmt)


# ---------------------------------------------------------------------------
# openpyxl-style objects
# ---------------------------------------------------------------------------


def test_font_aliases_and_copy() -> None:
    font = Font(name="Arial", sz=13, bold=True, u="double", strikethrough=True, color="red")
    assert font.size == 13.0
    assert font.sz == 13.0
    assert font.underline == "double"
    assert font.u == "double"
    assert font.strike is True
    assert font.strikethrough is True
    assert font.color == Color("FFFF0000")
    clone = font.copy()
    assert clone == font
    clone.bold = False
    assert font.bold is True


def test_font_mutation_changes_spec() -> None:
    font = Font()
    font.bold = True
    font.italic = True
    font.color = Color("00FF00")
    spec = font.to_spec()
    assert spec["bold"] is True and spec["italic"] is True
    assert spec["color"] == "FF00FF00"
    assert "Font(" in repr(font)


def test_pattern_fill_properties_and_conversion() -> None:
    fill = PatternFill(fill_type="solid", fgColor="FFFF00")
    assert fill.patternType == "solid"
    assert fill.fill_type == "solid"
    assert fill.pattern == "solid"
    assert fill.fg_color == Color("FFFFFF00")
    assert fill.bg_color.rgb is None
    assert fill.to_spec() == {"pattern": "solid", "fg_color": "FFFFFF00", "bg_color": None}
    fill2 = fill.copy()
    fill2.fg_color = "#00FF00"
    assert fill2.fg_color.rgb == "FF00FF00"
    assert fill.fg_color.rgb == "FFFFFF00"
    assert fill.start_color == fill.fgColor
    assert fill.end_color == fill.bgColor


def test_pattern_fill_without_pattern_but_with_color_becomes_solid() -> None:
    assert PatternFill(bgColor="red").to_spec()["fg_color"] == "FFFF0000"
    assert PatternFill(fg_color="blue").to_spec()["pattern"] == "solid"


def test_pattern_fill_patterned_colors_are_preserved() -> None:
    fill = PatternFill("darkGrid", fgColor="white", bgColor="black")
    assert fill.to_spec() == {"pattern": "darkGrid", "fg_color": "FFFFFFFF", "bg_color": "FF000000"}
    fill.fill_type = "lightTrellis"
    assert fill.to_spec()["pattern"] == "lightTrellis"


def test_pattern_fill_invalid_values() -> None:
    with pytest.raises(ValueError):
        PatternFill(patternType="zigzag")
    with pytest.raises(ValueError):
        PatternFill(patternType=99)


def test_side_border_conversion_and_copy() -> None:
    side = Side(style="thin", color="red")
    assert side.to_spec() == {"style": "thin", "color": "FFFF0000"}
    assert Side(style=1).style == "thin"
    assert Side(style="mediumDashDot").style == "dashDot"
    assert Side(style=None).style is None
    clone = side.copy()
    clone.style = "double"
    assert side.style == "thin"
    with pytest.raises(ValueError):
        Side(style="unknown")


def test_border_defaults_and_copy() -> None:
    border = Border(
        left=Side("thin", "red"),
        right=Side("medium"),
        top=Side("dashed", "blue"),
        bottom=Side("double"),
        diagonal=Side("dotted"),
    )
    spec = border.to_spec()
    assert spec["left"] == {"style": "thin", "color": "FFFF0000"}
    assert spec["right"] == {"style": "medium", "color": None}
    assert spec["top"] == {"style": "dashed", "color": "FF0000FF"}
    assert spec["diagonal"] == {"style": "dotted", "color": None}
    clone = border.copy()
    assert clone == border
    clone.left.style = "thick"
    assert border.left.style == "thin"
    with pytest.raises(TypeError):
        Border(left="thin")  # type: ignore[arg-type]


def test_default_border_is_empty() -> None:
    border = Border()
    assert border.left.style is None
    assert border == Border()
    assert "Border(" in repr(border)


def test_alignment_properties_and_aliases() -> None:
    alignment = Alignment(
        horizontal="center",
        vertical="vcenter",
        wrapText=True,
        rotation=45,
        indent=2,
        shrinkToFit=True,
    )
    assert alignment.horizontal == "center"
    assert alignment.vertical == "center"
    assert alignment.wrap_text is True
    assert alignment.wrapText is True
    assert alignment.text_rotation == 45
    assert alignment.shrink_to_fit is True
    assert alignment.shrinkToFit is True
    assert alignment.to_spec() == {
        "horizontal": "center",
        "vertical": "center",
        "wrap": True,
        "rotation": 45,
        "indent": 2,
        "shrink": True,
    }
    alignment.wrapText = False
    alignment.shrinkToFit = False
    alignment.rotation = -45
    assert alignment.wrap_text is False
    assert alignment.shrink_to_fit is False
    assert alignment.text_rotation == 135


def test_alignment_stacked_text_and_copy() -> None:
    alignment = Alignment(text_rotation=255)
    assert alignment.stacked is True
    assert alignment.rotation == 255
    assert alignment.to_spec()["rotation"] == 255
    clone = alignment.copy()
    assert clone.stacked is True and clone.rotation == 255
    clone.rotation = 30
    assert clone.stacked is False and clone.rotation == 30
    assert alignment.stacked is True
    assert "Alignment(" in repr(alignment)


@pytest.mark.parametrize(
    "kwargs",
    [
        {"horizontal": "middle"},
        {"vertical": "middle"},
        {"text_rotation": 181},
        {"text_rotation": -91},
        {"indent": -1},
        {"indent": 251},
    ],
)
def test_alignment_rejects_invalid(kwargs: dict) -> None:
    with pytest.raises(ValueError):
        Alignment(**kwargs)


def test_protection_copy_and_repr() -> None:
    protection = Protection(locked=False, hidden=True)
    assert protection.to_spec() == {"locked": False, "hidden": True}
    clone = protection.copy()
    assert clone == protection
    clone.locked = True
    assert protection.locked is False
    assert "Protection(" in repr(protection)


# ---------------------------------------------------------------------------
# StyleBundle and canonical specs
# ---------------------------------------------------------------------------


def test_default_spec_and_style_bundle() -> None:
    bundle = StyleBundle()
    assert is_default_spec(bundle.to_spec())
    assert bundle.font.bold is False
    assert bundle.number_format == "General"
    clone = bundle.copy()
    clone.font.bold = True
    clone.number_format = "0.00"
    assert bundle.font.bold is False
    assert not is_default_spec(clone.to_spec())


def test_style_from_spec_roundtrip() -> None:
    fmt = Format(
        {
            "bold": True,
            "italic": True,
            "underline": "double",
            "font_color": "red",
            "font_name": "Arial",
            "font_size": 13,
            "bg_color": "yellow",
            "border": 1,
            "border_color": "blue",
            "align": "center",
            "valign": "top",
            "text_wrap": True,
            "rotation": 30,
            "indent": 2,
            "shrink": True,
            "num_format": "#,##0.00",
            "locked": False,
            "hidden": True,
        }
    )
    bundle = style_from_spec(fmt.to_spec())
    assert bundle.font.bold and bundle.font.italic and bundle.font.underline == "double"
    assert bundle.font.name == "Arial" and bundle.font.size == 13.0
    assert bundle.font.color.rgb == "FFFF0000"
    assert bundle.fill.patternType == "solid" and bundle.fill.fgColor.rgb == "FFFFFF00"
    assert bundle.border.left.style == "thin" and bundle.border.left.color.rgb == "FF0000FF"
    assert bundle.alignment.horizontal == "center" and bundle.alignment.vertical == "top"
    assert bundle.alignment.wrap_text and bundle.alignment.text_rotation == 30
    assert bundle.alignment.indent == 2 and bundle.alignment.shrink_to_fit
    assert bundle.number_format == "#,##0.00"
    assert bundle.protection.locked is False and bundle.protection.hidden is True
    assert spec_key(bundle.to_spec()) == fmt.key()


def test_style_from_spec_stacked_rotation() -> None:
    bundle = style_from_spec({"alignment": {"rotation": 255}})
    assert bundle.alignment.stacked is True
    assert bundle.alignment.to_spec()["rotation"] == 255


def test_style_from_spec_ignores_background_for_solid_fill() -> None:
    bundle = style_from_spec(
        {"fill": {"pattern": "solid", "fg_color": "FFFF0000", "bg_color": "FF00FF00"}}
    )
    assert bundle.fill.fgColor.rgb == "FFFF0000"
    assert bundle.fill.bgColor.rgb is None


@pytest.mark.parametrize(
    "spec",
    [
        {"fill": {"pattern": "zigzag"}},
        {"alignment": {"horizontal": "middle"}},
        {"alignment": {"vertical": "middle"}},
        {"border": {"left": {"style": "wavy"}}},
        {"font": {"underline": "squiggly"}},
    ],
)
def test_style_from_spec_rejects_bad_values(spec: dict) -> None:
    with pytest.raises(ValueError):
        style_from_spec(spec)


def test_spec_key_is_stable_regardless_of_key_order() -> None:
    first = Format({"bold": True, "italic": True}).to_spec()
    second = {key: first[key] for key in reversed(list(first))}
    assert spec_key(first) == spec_key(second)
    assert isinstance(spec_key(first), str)


def test_coerce_format_spec_variants() -> None:
    fmt = Format({"bold": True})
    assert coerce_format_spec(None) is None
    assert coerce_format_spec(fmt) is fmt.to_spec()
    bundle = StyleBundle()
    assert coerce_format_spec(bundle) == bundle.to_spec()
    assert coerce_format_spec({"bold": True, "italic": True})["font"]["bold"] is True
    canonical = fmt.to_spec()
    coerced = coerce_format_spec(canonical)
    assert coerced == canonical
    assert coerced is not canonical


def test_coerce_format_spec_rejects_unsupported_type() -> None:
    with pytest.raises(TypeError):
        coerce_format_spec("bold")


def test_default_style_spec_is_not_mutated() -> None:
    snapshot = spec_key(DEFAULT_STYLE_SPEC)
    bundle = style_from_spec(DEFAULT_STYLE_SPEC)
    bundle.font.bold = True
    bundle.number_format = "0.00"
    assert spec_key(DEFAULT_STYLE_SPEC) == snapshot
    assert DEFAULT_STYLE_SPEC["number_format"] == "General"
