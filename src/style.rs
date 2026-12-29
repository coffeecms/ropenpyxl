//! Bidirectional conversion between calamine styles, rust_xlsxwriter formats
//! and the canonical Python style dictionary used by the high-level package.

use std::fmt;

use calamine::{
    Alignment as CAlignment, Border as CBorder, BorderStyle as CBorderStyle, Borders as CBorders,
    Color as CColor, Fill as CFill, FillPattern as CFillPattern, Font as CFont,
    HorizontalAlignment as CHorizontal, Style as CStyle, TextRotation as CTextRotation,
    UnderlineStyle as CUnderline, VerticalAlignment as CVertical,
};
use pyo3::exceptions::{PyTypeError, PyValueError};
use pyo3::prelude::*;
use pyo3::types::{PyAny, PyDict};
use rust_xlsxwriter::{
    Color as XColor, Format, FormatAlign, FormatBorder, FormatPattern, FormatUnderline,
};

// ---------------------------------------------------------------------------
// Color helpers
// ---------------------------------------------------------------------------

/// Convert a calamine color to an eight digit ARGB hex string (`FFRRGGBB`).
pub fn color_to_argb(color: &CColor) -> String {
    format!("{:08X}", color.to_argb())
}

/// Parse a canonical color string into a rust_xlsxwriter RGB color.
pub fn parse_color(value: &str) -> Option<XColor> {
    let trimmed = value.trim();
    let lower = trimmed.to_ascii_lowercase();
    let named = match lower.as_str() {
        "black" => Some(0x000000),
        "white" => Some(FFFFFF),
        "red" => Some(0xFF0000),
        "green" => Some(0x008000),
        "lime" => Some(0x00FF00),
        "blue" => Some(0x0000FF),
        "yellow" => Some(0xFFFF00),
        "cyan" | "aqua" => Some(0x00FFFF),
        "magenta" | "fuchsia" => Some(0xFF00FF),
        "gray" | "grey" => Some(0x808080),
        "silver" => Some(0xC0C0C0),
        "maroon" => Some(0x800000),
        "olive" => Some(0x808000),
        "navy" => Some(0x000080),
        "purple" => Some(0x800080),
        "teal" => Some(0x008080),
        "orange" => Some(0xFFA500),
        _ => None,
    };
    if let Some(rgb) = named {
        return Some(XColor::RGB(rgb));
    }

    let hex = lower
        .strip_prefix('#')
        .or_else(|| lower.strip_prefix("0x"))
        .unwrap_or(&lower);
    let rgb = match hex.len() {
        6 => u32::from_str_radix(hex, 16).ok(),
        8 => u32::from_str_radix(&hex[2..], 16).ok(),
        _ => None,
    }?;
    Some(XColor::RGB(rgb & 0x00FF_FFFF))
}

const FFFFFF: u32 = 0x00FF_FFFF;

// ---------------------------------------------------------------------------
// calamine -> rust_xlsxwriter mappings
// ---------------------------------------------------------------------------

fn calamine_color_to_x(color: &CColor) -> XColor {
    XColor::RGB(((color.red as u32) << 16) | ((color.green as u32) << 8) | color.blue as u32)
}

fn format_pattern_from_str(value: &str) -> Option<FormatPattern> {
    let pattern = match value {
        "none" | "None" | "" => FormatPattern::None,
        "solid" => FormatPattern::Solid,
        "mediumGray" => FormatPattern::MediumGray,
        "darkGray" => FormatPattern::DarkGray,
        "lightGray" => FormatPattern::LightGray,
        "gray125" => FormatPattern::Gray125,
        "gray0625" => FormatPattern::Gray0625,
        "darkHorizontal" => FormatPattern::DarkHorizontal,
        "darkVertical" => FormatPattern::DarkVertical,
        "darkDown" => FormatPattern::DarkDown,
        "darkUp" => FormatPattern::DarkUp,
        "darkGrid" => FormatPattern::DarkGrid,
        "darkTrellis" => FormatPattern::DarkTrellis,
        "lightHorizontal" => FormatPattern::LightHorizontal,
        "lightVertical" => FormatPattern::LightVertical,
        "lightDown" => FormatPattern::LightDown,
        "lightUp" => FormatPattern::LightUp,
        "lightGrid" => FormatPattern::LightGrid,
        "lightTrellis" => FormatPattern::LightTrellis,
        _ => return None,
    };
    Some(pattern)
}

fn format_pattern_to_str(pattern: CFillPattern) -> Option<&'static str> {
    match pattern {
        CFillPattern::None => None,
        CFillPattern::Solid => Some("solid"),
        CFillPattern::MediumGray => Some("mediumGray"),
        CFillPattern::DarkGray => Some("darkGray"),
        CFillPattern::LightGray => Some("lightGray"),
        CFillPattern::Gray125 => Some("gray125"),
        CFillPattern::Gray0625 => Some("gray0625"),
        CFillPattern::DarkHorizontal => Some("darkHorizontal"),
        CFillPattern::DarkVertical => Some("darkVertical"),
        CFillPattern::DarkDown => Some("darkDown"),
        CFillPattern::DarkUp => Some("darkUp"),
        CFillPattern::DarkGrid => Some("darkGrid"),
        CFillPattern::DarkTrellis => Some("darkTrellis"),
        CFillPattern::LightHorizontal => Some("lightHorizontal"),
        CFillPattern::LightVertical => Some("lightVertical"),
        CFillPattern::LightDown => Some("lightDown"),
        CFillPattern::LightUp => Some("lightUp"),
        CFillPattern::LightGrid => Some("lightGrid"),
        CFillPattern::LightTrellis => Some("lightTrellis"),
        _ => None,
    }
}

fn format_border_from_str(value: &str) -> Option<FormatBorder> {
    let border = match value {
        "none" | "None" | "" => FormatBorder::None,
        "thin" => FormatBorder::Thin,
        "medium" => FormatBorder::Medium,
        "dashed" => FormatBorder::Dashed,
        "dotted" => FormatBorder::Dotted,
        "thick" => FormatBorder::Thick,
        "double" => FormatBorder::Double,
        "hair" => FormatBorder::Hair,
        "mediumDashed" => FormatBorder::MediumDashed,
        "dashDot" => FormatBorder::DashDot,
        "mediumDashDot" => FormatBorder::DashDot,
        "dashDotDot" => FormatBorder::DashDotDot,
        "mediumDashDotDot" => FormatBorder::DashDotDot,
        "slantDashDot" => FormatBorder::SlantDashDot,
        _ => return None,
    };
    Some(border)
}

fn border_style_to_str(style: CBorderStyle) -> Option<&'static str> {
    match style {
        CBorderStyle::None => None,
        CBorderStyle::Thin => Some("thin"),
        CBorderStyle::Medium => Some("medium"),
        CBorderStyle::Thick => Some("thick"),
        CBorderStyle::Double => Some("double"),
        CBorderStyle::Hair => Some("hair"),
        CBorderStyle::Dashed => Some("dashed"),
        CBorderStyle::Dotted => Some("dotted"),
        CBorderStyle::MediumDashed => Some("mediumDashed"),
        CBorderStyle::DashDot => Some("dashDot"),
        CBorderStyle::MediumDashDot => Some("dashDot"),
        CBorderStyle::DashDotDot => Some("dashDotDot"),
        CBorderStyle::MediumDashDotDot => Some("dashDotDot"),
        CBorderStyle::SlantDashDot => Some("slantDashDot"),
        _ => None,
    }
}

fn border_to_x(style: CBorderStyle) -> FormatBorder {
    match style {
        CBorderStyle::None => FormatBorder::None,
        CBorderStyle::Thin => FormatBorder::Thin,
        CBorderStyle::Medium => FormatBorder::Medium,
        CBorderStyle::Thick => FormatBorder::Thick,
        CBorderStyle::Double => FormatBorder::Double,
        CBorderStyle::Hair => FormatBorder::Hair,
        CBorderStyle::Dashed => FormatBorder::Dashed,
        CBorderStyle::Dotted => FormatBorder::Dotted,
        CBorderStyle::MediumDashed => FormatBorder::MediumDashed,
        CBorderStyle::DashDot => FormatBorder::DashDot,
        CBorderStyle::MediumDashDot => FormatBorder::DashDot,
        CBorderStyle::DashDotDot => FormatBorder::DashDotDot,
        CBorderStyle::MediumDashDotDot => FormatBorder::DashDotDot,
        CBorderStyle::SlantDashDot => FormatBorder::SlantDashDot,
        _ => FormatBorder::None,
    }
}

fn underline_from_str(value: &str) -> Option<FormatUnderline> {
    let underline = match value {
        "single" | "Single" => FormatUnderline::Single,
        "double" | "Double" => FormatUnderline::Double,
        "singleAccounting" | "single_accounting" => FormatUnderline::SingleAccounting,
        "doubleAccounting" | "double_accounting" => FormatUnderline::DoubleAccounting,
        _ => return None,
    };
    Some(underline)
}

fn underline_to_str(underline: CUnderline) -> Option<&'static str> {
    match underline {
        CUnderline::None => None,
        CUnderline::Single => Some("single"),
        CUnderline::Double => Some("double"),
        CUnderline::SingleAccounting => Some("singleAccounting"),
        CUnderline::DoubleAccounting => Some("doubleAccounting"),
        _ => None,
    }
}

fn horizontal_from_str(value: &str) -> Option<FormatAlign> {
    let align = match value {
        "left" => FormatAlign::Left,
        "center" => FormatAlign::Center,
        "centerContinuous" | "center_across" | "centerAcross" => FormatAlign::CenterAcross,
        "right" => FormatAlign::Right,
        "fill" => FormatAlign::Fill,
        "justify" => FormatAlign::Justify,
        "distributed" => FormatAlign::Distributed,
        "general" => FormatAlign::General,
        _ => return None,
    };
    Some(align)
}

fn vertical_from_str(value: &str) -> Option<FormatAlign> {
    let align = match value {
        "top" => FormatAlign::Top,
        "center" | "vcenter" | "verticalCenter" => FormatAlign::VerticalCenter,
        "bottom" => FormatAlign::Bottom,
        "justify" | "vjustify" | "verticalJustify" => FormatAlign::VerticalJustify,
        "distributed" | "vdistributed" | "verticalDistributed" => FormatAlign::VerticalDistributed,
        _ => return None,
    };
    Some(align)
}

fn horizontal_to_str(align: CHorizontal) -> Option<&'static str> {
    match align {
        CHorizontal::General => None,
        CHorizontal::Left => Some("left"),
        CHorizontal::Center => Some("center"),
        CHorizontal::CenterContinuous => Some("centerContinuous"),
        CHorizontal::Right => Some("right"),
        CHorizontal::Justify => Some("justify"),
        CHorizontal::Distributed => Some("distributed"),
        CHorizontal::Fill => Some("fill"),
        _ => None,
    }
}

fn vertical_to_str(align: CVertical) -> Option<&'static str> {
    match align {
        CVertical::Top => Some("top"),
        CVertical::Center => Some("center"),
        CVertical::Bottom => None,
        CVertical::Justify => Some("justify"),
        CVertical::Distributed => Some("distributed"),
        _ => None,
    }
}

fn rotation_to_i64(rotation: CTextRotation) -> i64 {
    match rotation {
        CTextRotation::None => 0,
        CTextRotation::Degrees(degrees) => i64::from(degrees),
        CTextRotation::Stacked => 255,
        _ => 0,
    }
}

// ---------------------------------------------------------------------------
// Python dict helpers
// ---------------------------------------------------------------------------

fn item_opt<'py>(dict: &Bound<'py, PyDict>, key: &str) -> PyResult<Option<Bound<'py, PyAny>>> {
    dict.get_item(key)
}

fn subdict_opt<'py>(dict: &Bound<'py, PyDict>, key: &str) -> PyResult<Option<Bound<'py, PyDict>>> {
    match item_opt(dict, key)? {
        None => Ok(None),
        Some(value) if value.is_none() => Ok(None),
        Some(value) => match value.cast_into::<PyDict>() {
            Ok(nested) => Ok(Some(nested)),
            Err(_) => Err(PyTypeError::new_err(format!(
                "style section '{key}' must be a dict"
            ))),
        },
    }
}

fn opt_string(dict: &Bound<'_, PyDict>, key: &str) -> PyResult<Option<String>> {
    match item_opt(dict, key)? {
        None => Ok(None),
        Some(value) if value.is_none() => Ok(None),
        Some(value) => Ok(Some(value.extract::<String>()?)),
    }
}

fn get_bool(dict: &Bound<'_, PyDict>, key: &str, default: bool) -> PyResult<bool> {
    match item_opt(dict, key)? {
        None => Ok(default),
        Some(value) if value.is_none() => Ok(default),
        Some(value) => value.extract::<bool>(),
    }
}

fn get_f64(dict: &Bound<'_, PyDict>, key: &str, default: f64) -> PyResult<f64> {
    match item_opt(dict, key)? {
        None => Ok(default),
        Some(value) if value.is_none() => Ok(default),
        Some(value) => value.extract::<f64>(),
    }
}

fn get_i64(dict: &Bound<'_, PyDict>, key: &str, default: i64) -> PyResult<i64> {
    match item_opt(dict, key)? {
        None => Ok(default),
        Some(value) if value.is_none() => Ok(default),
        Some(value) => value.extract::<i64>(),
    }
}

fn required_color(value: &str, label: &str) -> PyResult<XColor> {
    parse_color(value)
        .ok_or_else(|| PyValueError::new_err(format!("invalid {label} color: '{value}'")))
}

// ---------------------------------------------------------------------------
// Canonical Python style dict -> rust_xlsxwriter Format
// ---------------------------------------------------------------------------

/// Build a `rust_xlsxwriter::Format` from the canonical style dictionary.
pub fn format_from_spec(spec: &Bound<'_, PyDict>) -> PyResult<Format> {
    let mut format = Format::new();

    // ----- font -----
    if let Some(font) = subdict_opt(spec, "font")? {
        if let Some(name) = opt_string(&font, "name")? {
            if !name.is_empty() {
                format = format.set_font_name(name);
            }
        }
        let size = get_f64(&font, "size", 0.0)?;
        if size > 0.0 {
            format = format.set_font_size(size);
        }
        if get_bool(&font, "bold", false)? {
            format = format.set_bold();
        }
        if get_bool(&font, "italic", false)? {
            format = format.set_italic();
        }
        if let Some(underline) = opt_string(&font, "underline")? {
            if let Some(kind) = underline_from_str(&underline) {
                format = format.set_underline(kind);
            } else if !underline.is_empty() && underline != "none" {
                return Err(PyValueError::new_err(format!(
                    "invalid underline style: '{underline}'"
                )));
            }
        }
        if get_bool(&font, "strike", false)? {
            format = format.set_font_strikethrough();
        }
        if let Some(color) = opt_string(&font, "color")? {
            if !color.is_empty() {
                format = format.set_font_color(required_color(&color, "font")?);
            }
        }
    }

    // ----- fill -----
    if let Some(fill) = subdict_opt(spec, "fill")? {
        let mut pattern = opt_string(&fill, "pattern")?;
        let mut fg = opt_string(&fill, "fg_color")?;
        let bg = opt_string(&fill, "bg_color")?;
        let has_fg = fg.as_deref().is_some_and(|c| !c.is_empty());
        let has_bg = bg.as_deref().is_some_and(|c| !c.is_empty());

        // A fill colour without an explicit pattern means a solid fill.
        // This mirrors xlsxwriter's `set_bg_color()` convenience.
        if !has_fg && has_bg && (pattern.is_none() || pattern.as_deref() == Some("none")) {
            pattern = Some("solid".to_string());
            fg = bg.clone();
        } else if pattern.as_deref() == Some("solid") && !has_fg && has_bg {
            fg = bg.clone();
        }

        if let Some(pattern) = pattern {
            let parsed = format_pattern_from_str(&pattern).ok_or_else(|| {
                PyValueError::new_err(format!("invalid fill pattern: '{pattern}'"))
            })?;
            if parsed != FormatPattern::None {
                format = format.set_pattern(parsed);
            }
        }
        if let Some(color) = fg {
            if !color.is_empty() {
                format = format.set_foreground_color(required_color(&color, "fill foreground")?);
            }
        }
        // For solid fills the foreground colour is the visible fill colour.
        // Only emit a background colour for patterned fills.
        if let Some(color) = bg {
            let is_solid = opt_string(&fill, "pattern")?.as_deref() == Some("solid")
                || opt_string(&fill, "pattern")?.is_none();
            if !color.is_empty() && !is_solid {
                format = format.set_background_color(required_color(&color, "fill background")?);
            }
        }
    }

    // ----- borders -----
    if let Some(border) = subdict_opt(spec, "border")? {
        for side in ["left", "right", "top", "bottom", "diagonal"] {
            let Some(side_dict) = subdict_opt(&border, side)? else {
                continue;
            };
            let style = opt_string(&side_dict, "style")?;
            let color = opt_string(&side_dict, "color")?;
            let Some(style) = style.filter(|s| !s.is_empty() && s != "none") else {
                continue;
            };
            let line = format_border_from_str(&style)
                .ok_or_else(|| PyValueError::new_err(format!("invalid border style: '{style}'")))?;
            let color = match color {
                Some(c) if !c.is_empty() => Some(required_color(&c, "border")?),
                _ => None,
            };
            format = match side {
                "left" => {
                    let f = format.set_border_left(line);
                    match color {
                        Some(c) => f.set_border_left_color(c),
                        None => f,
                    }
                }
                "right" => {
                    let f = format.set_border_right(line);
                    match color {
                        Some(c) => f.set_border_right_color(c),
                        None => f,
                    }
                }
                "top" => {
                    let f = format.set_border_top(line);
                    match color {
                        Some(c) => f.set_border_top_color(c),
                        None => f,
                    }
                }
                "bottom" => {
                    let f = format.set_border_bottom(line);
                    match color {
                        Some(c) => f.set_border_bottom_color(c),
                        None => f,
                    }
                }
                _ => {
                    let f = format.set_border_diagonal(line);
                    match color {
                        Some(c) => f.set_border_diagonal_color(c),
                        None => f,
                    }
                }
            };
        }
    }

    // ----- alignment -----
    if let Some(alignment) = subdict_opt(spec, "alignment")? {
        if let Some(horizontal) = opt_string(&alignment, "horizontal")? {
            if let Some(kind) = horizontal_from_str(&horizontal) {
                format = format.set_align(kind);
            } else {
                return Err(PyValueError::new_err(format!(
                    "invalid horizontal alignment: '{horizontal}'"
                )));
            }
        }
        if let Some(vertical) = opt_string(&alignment, "vertical")? {
            if let Some(kind) = vertical_from_str(&vertical) {
                format = format.set_align(kind);
            } else {
                return Err(PyValueError::new_err(format!(
                    "invalid vertical alignment: '{vertical}'"
                )));
            }
        }
        if get_bool(&alignment, "wrap", false)? {
            format = format.set_text_wrap();
        }
        let rotation = get_i64(&alignment, "rotation", 0)?;
        if rotation != 0 {
            let angle = if rotation == 255 || rotation == 270 {
                270
            } else if !(-90..=90).contains(&rotation) {
                -(rotation - 90)
            } else {
                rotation
            };
            let angle = angle.clamp(-90, 270) as i16;
            format = format.set_rotation(angle);
        }
        let indent = get_i64(&alignment, "indent", 0)?;
        if indent > 0 {
            format = format.set_indent(indent.min(255) as u8);
        }
        if get_bool(&alignment, "shrink", false)? {
            format = format.set_shrink();
        }
    }

    // ----- number format -----
    if let Some(number_format) = opt_string(spec, "number_format")? {
        if !number_format.is_empty() && number_format != "General" {
            format = format.set_num_format(number_format);
        }
    }

    // ----- protection -----
    if let Some(protection) = subdict_opt(spec, "protection")? {
        if !get_bool(&protection, "locked", true)? {
            format = format.set_unlocked();
        }
        if get_bool(&protection, "hidden", false)? {
            format = format.set_hidden();
        }
    }

    Ok(format)
}

// ---------------------------------------------------------------------------
// calamine Style -> rust_xlsxwriter Format (fast path for workbook copy)
// ---------------------------------------------------------------------------

/// Convert a calamine style directly into an xlsxwriter format.
pub fn calamine_style_to_format(style: &CStyle) -> Format {
    let mut format = Format::new();

    if let Some(font) = &style.font {
        if let Some(name) = &font.name {
            format = format.set_font_name(name.clone());
        }
        if let Some(size) = font.size {
            if size > 0.0 {
                format = format.set_font_size(size);
            }
        }
        if font.is_bold() {
            format = format.set_bold();
        }
        if font.is_italic() {
            format = format.set_italic();
        }
        match font.underline {
            CUnderline::Single => format = format.set_underline(FormatUnderline::Single),
            CUnderline::Double => format = format.set_underline(FormatUnderline::Double),
            CUnderline::SingleAccounting => {
                format = format.set_underline(FormatUnderline::SingleAccounting);
            }
            CUnderline::DoubleAccounting => {
                format = format.set_underline(FormatUnderline::DoubleAccounting);
            }
            _ => {}
        }
        if font.strikethrough {
            format = format.set_font_strikethrough();
        }
        if let Some(color) = &font.color {
            format = format.set_font_color(calamine_color_to_x(color));
        }
    }

    if let Some(fill) = &style.fill {
        if fill.pattern != CFillPattern::None {
            if let Some(pattern) =
                format_pattern_from_str(format_pattern_to_str(fill.pattern).unwrap_or("none"))
            {
                format = format.set_pattern(pattern);
            }
        }
        if let Some(color) = &fill.foreground_color {
            format = format.set_foreground_color(calamine_color_to_x(color));
        }
        if let Some(color) = &fill.background_color {
            if fill.pattern != CFillPattern::Solid {
                format = format.set_background_color(calamine_color_to_x(color));
            }
        }
    }

    if let Some(borders) = &style.borders {
        let sides: [(&CBorder, u8); 4] = [
            (&borders.left, 0),
            (&borders.right, 1),
            (&borders.top, 2),
            (&borders.bottom, 3),
        ];
        for (side, which) in sides {
            if !side.is_visible() {
                continue;
            }
            let line = border_to_x(side.style);
            let color = side.color.as_ref().map(calamine_color_to_x);
            format = match (which, color) {
                (0, Some(c)) => format.set_border_left(line).set_border_left_color(c),
                (0, None) => format.set_border_left(line),
                (1, Some(c)) => format.set_border_right(line).set_border_right_color(c),
                (1, None) => format.set_border_right(line),
                (2, Some(c)) => format.set_border_top(line).set_border_top_color(c),
                (2, None) => format.set_border_top(line),
                (3, Some(c)) => format.set_border_bottom(line).set_border_bottom_color(c),
                _ => format.set_border_bottom(line),
            };
        }
        let diagonal = if borders.diagonal_down.is_visible() {
            Some(&borders.diagonal_down)
        } else if borders.diagonal_up.is_visible() {
            Some(&borders.diagonal_up)
        } else {
            None
        };
        if let Some(side) = diagonal {
            let line = border_to_x(side.style);
            format = format.set_border_diagonal(line);
            if let Some(color) = &side.color {
                format = format.set_border_diagonal_color(calamine_color_to_x(color));
            }
        }
    }

    if let Some(alignment) = &style.alignment {
        if let Some(kind) =
            horizontal_from_str(horizontal_to_str(alignment.horizontal).unwrap_or("general"))
        {
            if kind != FormatAlign::General {
                format = format.set_align(kind);
            }
        }
        if let Some(kind) = vertical_from_str(vertical_to_str(alignment.vertical).unwrap_or("")) {
            format = format.set_align(kind);
        }
        match alignment.text_rotation {
            CTextRotation::None => {}
            CTextRotation::Degrees(degrees) => {
                let degrees = i16::try_from(degrees).unwrap_or(0);
                let angle = if degrees > 90 {
                    -(degrees - 90)
                } else {
                    degrees
                };
                if angle != 0 {
                    format = format.set_rotation(angle);
                }
            }
            CTextRotation::Stacked => format = format.set_rotation(270),
            _ => {}
        }
        if alignment.wrap_text {
            format = format.set_text_wrap();
        }
        if let Some(indent) = alignment.indent {
            if indent > 0 {
                format = format.set_indent(indent);
            }
        }
        if alignment.shrink_to_fit {
            format = format.set_shrink();
        }
    }

    if let Some(number_format) = &style.number_format {
        if !number_format.format_code.is_empty() && number_format.format_code != "General" {
            format = format.set_num_format(number_format.format_code.clone());
        }
    }

    if let Some(protection) = &style.protection {
        if !protection.locked {
            format = format.set_unlocked();
        }
        if protection.hidden {
            format = format.set_hidden();
        }
    }

    format
}

/// Return a stable cache key for a calamine style.
pub fn calamine_style_key(style: &CStyle) -> String {
    format!("{style:?}")
}

// ---------------------------------------------------------------------------
// calamine Style -> canonical Python style dict
// ---------------------------------------------------------------------------

fn set_opt_string(dict: &Bound<'_, PyDict>, key: &str, value: Option<String>) -> PyResult<()> {
    match value {
        Some(text) => dict.set_item(key, text),
        None => dict.set_item(key, dict.py().None()),
    }
}

fn set_opt_f64(dict: &Bound<'_, PyDict>, key: &str, value: Option<f64>) -> PyResult<()> {
    match value {
        Some(number) => dict.set_item(key, number),
        None => dict.set_item(key, dict.py().None()),
    }
}

fn font_to_pydict(py: Python<'_>, font: Option<&CFont>) -> PyResult<Py<PyAny>> {
    let dict = PyDict::new(py);
    match font {
        Some(font) => {
            set_opt_string(&dict, "name", font.name.clone())?;
            set_opt_f64(&dict, "size", font.size)?;
            dict.set_item("bold", font.is_bold())?;
            dict.set_item("italic", font.is_italic())?;
            set_opt_string(
                &dict,
                "underline",
                underline_to_str(font.underline).map(str::to_string),
            )?;
            dict.set_item("strike", font.strikethrough)?;
            set_opt_string(&dict, "color", font.color.as_ref().map(color_to_argb))?;
        }
        None => {
            dict.set_item("name", py.None())?;
            dict.set_item("size", py.None())?;
            dict.set_item("bold", false)?;
            dict.set_item("italic", false)?;
            dict.set_item("underline", py.None())?;
            dict.set_item("strike", false)?;
            dict.set_item("color", py.None())?;
        }
    }
    Ok(dict.into_any().unbind())
}

fn fill_to_pydict(py: Python<'_>, fill: Option<&CFill>) -> PyResult<Py<PyAny>> {
    let dict = PyDict::new(py);
    match fill {
        Some(fill) => {
            set_opt_string(
                &dict,
                "pattern",
                format_pattern_to_str(fill.pattern).map(str::to_string),
            )?;
            set_opt_string(
                &dict,
                "fg_color",
                fill.foreground_color.as_ref().map(color_to_argb),
            )?;
            // For solid fills the background colour is Excel's internal
            // indexed placeholder, not a user-visible colour.
            let background = if fill.pattern == CFillPattern::Solid {
                None
            } else {
                fill.background_color.as_ref().map(color_to_argb)
            };
            set_opt_string(&dict, "bg_color", background)?;
        }
        None => {
            dict.set_item("pattern", py.None())?;
            dict.set_item("fg_color", py.None())?;
            dict.set_item("bg_color", py.None())?;
        }
    }
    Ok(dict.into_any().unbind())
}

fn side_to_pydict(py: Python<'_>, border: Option<&CBorder>) -> PyResult<Py<PyAny>> {
    let dict = PyDict::new(py);
    match border {
        Some(border) => {
            set_opt_string(
                &dict,
                "style",
                border_style_to_str(border.style).map(str::to_string),
            )?;
            set_opt_string(&dict, "color", border.color.as_ref().map(color_to_argb))?;
        }
        None => {
            dict.set_item("style", py.None())?;
            dict.set_item("color", py.None())?;
        }
    }
    Ok(dict.into_any().unbind())
}

fn borders_to_pydict(py: Python<'_>, borders: Option<&CBorders>) -> PyResult<Py<PyAny>> {
    let dict = PyDict::new(py);
    dict.set_item("left", side_to_pydict(py, borders.map(|b| &b.left))?)?;
    dict.set_item("right", side_to_pydict(py, borders.map(|b| &b.right))?)?;
    dict.set_item("top", side_to_pydict(py, borders.map(|b| &b.top))?)?;
    dict.set_item("bottom", side_to_pydict(py, borders.map(|b| &b.bottom))?)?;
    let diagonal = borders.and_then(|b| {
        if b.diagonal_down.is_visible() {
            Some(&b.diagonal_down)
        } else if b.diagonal_up.is_visible() {
            Some(&b.diagonal_up)
        } else {
            None
        }
    });
    dict.set_item("diagonal", side_to_pydict(py, diagonal)?)?;
    Ok(dict.into_any().unbind())
}

fn alignment_to_pydict(py: Python<'_>, alignment: Option<&CAlignment>) -> PyResult<Py<PyAny>> {
    let dict = PyDict::new(py);
    match alignment {
        Some(alignment) => {
            set_opt_string(
                &dict,
                "horizontal",
                horizontal_to_str(alignment.horizontal).map(str::to_string),
            )?;
            set_opt_string(
                &dict,
                "vertical",
                vertical_to_str(alignment.vertical).map(str::to_string),
            )?;
            dict.set_item("wrap", alignment.wrap_text)?;
            dict.set_item("rotation", rotation_to_i64(alignment.text_rotation))?;
            dict.set_item("indent", i64::from(alignment.indent.unwrap_or(0)))?;
            dict.set_item("shrink", alignment.shrink_to_fit)?;
        }
        None => {
            dict.set_item("horizontal", py.None())?;
            dict.set_item("vertical", py.None())?;
            dict.set_item("wrap", false)?;
            dict.set_item("rotation", 0)?;
            dict.set_item("indent", 0)?;
            dict.set_item("shrink", false)?;
        }
    }
    Ok(dict.into_any().unbind())
}

/// Whether a calamine style has no visible effect compared with Excel's
/// built-in default cell style (Calibri 11, General format, no fill/borders).
pub fn is_effectively_default(style: &CStyle) -> bool {
    if style.is_empty() {
        return true;
    }

    let font_is_default = match &style.font {
        None => true,
        Some(font) => {
            let name_ok = match font.name.as_deref() {
                None => true,
                Some(name) => name.eq_ignore_ascii_case("Calibri"),
            };
            let size_ok = match font.size {
                None => true,
                Some(size) => (size - 11.0).abs() < 1e-9,
            };
            let color_ok = match &font.color {
                None => true,
                Some(color) => color.red == 0 && color.green == 0 && color.blue == 0,
            };
            name_ok
                && size_ok
                && color_ok
                && !font.is_bold()
                && !font.is_italic()
                && !font.has_underline()
                && !font.has_strikethrough()
        }
    };
    if !font_is_default {
        return false;
    }

    if let Some(fill) = &style.fill {
        if fill.pattern != CFillPattern::None {
            return false;
        }
    }

    if let Some(borders) = &style.borders {
        if borders.has_visible_borders() {
            return false;
        }
    }

    if let Some(alignment) = &style.alignment {
        let horizontal_default = alignment.horizontal == CHorizontal::General;
        let vertical_default = alignment.vertical == CVertical::Bottom;
        let rotation_default = matches!(alignment.text_rotation, CTextRotation::None);
        let indent_default = alignment.indent.unwrap_or(0) == 0;
        if !(horizontal_default
            && vertical_default
            && rotation_default
            && indent_default
            && !alignment.wrap_text
            && !alignment.shrink_to_fit)
        {
            return false;
        }
    }

    if let Some(number_format) = &style.number_format {
        if !number_format.format_code.is_empty() && number_format.format_code != "General" {
            return false;
        }
    }

    if let Some(protection) = &style.protection {
        if !protection.locked || protection.hidden {
            return false;
        }
    }

    true
}

/// Convert a calamine style into the canonical Python style dictionary.
pub fn style_to_pydict(py: Python<'_>, style: &CStyle) -> PyResult<Py<PyAny>> {
    let dict = PyDict::new(py);
    dict.set_item("font", font_to_pydict(py, style.font.as_ref())?)?;
    dict.set_item("fill", fill_to_pydict(py, style.fill.as_ref())?)?;
    dict.set_item("border", borders_to_pydict(py, style.borders.as_ref())?)?;
    dict.set_item(
        "alignment",
        alignment_to_pydict(py, style.alignment.as_ref())?,
    )?;

    let number_format = style
        .number_format
        .as_ref()
        .map(|nf| nf.format_code.clone())
        .unwrap_or_else(|| "General".to_string());
    dict.set_item("number_format", number_format)?;

    let (locked, hidden) = style
        .protection
        .as_ref()
        .map(|p| (p.locked, p.hidden))
        .unwrap_or((true, false));
    let protection = PyDict::new(py);
    protection.set_item("locked", locked)?;
    protection.set_item("hidden", hidden)?;
    dict.set_item("protection", protection)?;
    Ok(dict.into_any().unbind())
}

/// Wrapper used only in diagnostics/tests to render a style summary.
pub struct StyleSummary<'a>(pub &'a CStyle);

impl fmt::Display for StyleSummary<'_> {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        write!(f, "{}", calamine_style_key(self.0))
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn parses_hex_and_named_colors() {
        assert!(matches!(
            parse_color("#FF0000"),
            Some(XColor::RGB(0xFF0000))
        ));
        assert!(matches!(
            parse_color("FFFF0000"),
            Some(XColor::RGB(0xFF0000))
        ));
        assert!(matches!(parse_color("red"), Some(XColor::RGB(0xFF0000))));
        assert!(matches!(
            parse_color("0x00FF00"),
            Some(XColor::RGB(0x00FF00))
        ));
        assert!(parse_color("not-a-color").is_none());
        assert!(parse_color("#12345").is_none());
    }

    #[test]
    fn maps_patterns_and_borders() {
        assert_eq!(format_pattern_from_str("solid"), Some(FormatPattern::Solid));
        assert_eq!(format_pattern_from_str("nope"), None);
        assert_eq!(format_border_from_str("thin"), Some(FormatBorder::Thin));
        assert_eq!(
            format_border_from_str("mediumDashDot"),
            Some(FormatBorder::DashDot)
        );
        assert_eq!(format_border_from_str("bogus"), None);
    }

    #[test]
    fn argb_roundtrip() {
        let color = CColor {
            alpha: 0x80,
            red: 0x12,
            green: 0x34,
            blue: 0x56,
        };
        let hex = color_to_argb(&color);
        assert_eq!(hex, "80123456");
        assert!(matches!(parse_color(&hex), Some(XColor::RGB(0x123456))));
    }
}
