---
title: API reference — ropenpyxl Python Excel library
description: Complete ropenpyxl API reference — load_workbook, Workbook, Worksheet, ReadOnly and WriteOnly classes, Format styles, records, pandas adapters, copy_workbook, utilities and error types.
keywords: ropenpyxl API, load_workbook, Workbook Python Excel, write_only Excel, read_only Excel Rust, Format style, pandas Excel, MintSource
---

# API reference

ropenpyxl is developed by
[MintSource](https://mintsource.dev/?utm_source=docs&utm_medium=api&utm_campaign=ropenpyxl&utm_content=intro "MintSource software studio") ·
source at [github.com/coffeecms/ropenpyxl](https://github.com/coffeecms/ropenpyxl).

This page summarises the public API. Signatures are shown in Python syntax;
all classes and functions are importable from the top-level `ropenpyxl` package
unless noted.

---

## Loading workbooks

### `load_workbook(filename, *, read_only=False, data_only=False, keep_vba=False, keep_links=True, rich_text=False, memory_mode=None, temp_dir=None)`

Open a workbook from a path, `bytes`, `bytearray`, `memoryview` or binary
file-like object.

* `read_only=True` returns a `ReadOnlyWorkbook` backed directly by the native
  reader. Worksheet parsing is lazy; rows stream one tuple at a time.
* `read_only=False` (default) returns an editable `Workbook` that preserves
  untouched values, formulas, styles, merges, hyperlinks and visibility when
  saved. `memory_mode` other than `None`/`"standard"` raises `ValueError`.
* `data_only=True` substitutes cached formula results for formulas. Saving an
  editable workbook loaded this way writes cached values instead of formulas.
* `keep_vba`, `keep_links`, `rich_text` are accepted for openpyxl signature
  compatibility and validated as booleans; they do not alter editable save
  output. Use `copy_workbook(..., preserve_vba=True)` for byte-level macro
  preservation.
* Raises `FileNotFoundError` for missing paths, `ValueError`/`OSError` for
  corrupt/unsupported containers, `TypeError` for invalid flag or source types.

### `copy_workbook(source, target=None, *, data_only=False, preserve_styles=True, preserve_formulas=True, preserve_vba=False)`

Native structured copy. Preserves values, formulas (+ cached results), cell
styles, merged ranges, hyperlinks, sheet visibility, defined names and core
document properties. If `target` is `None`, returns `bytes`; otherwise accepts a
path or binary file-like object and returns `None`.

`preserve_vba=True` requires a filesystem path source and performs a
byte-for-byte copy (macros and all other parts intact). `data_only=True`
replaces formulas with cached values and disables formula preservation.

---

## Read-only objects

### `ReadOnlyWorkbook`

Attributes/properties: `sheetnames`, `worksheets`, `sheets`, `active`,
`properties`, `defined_names`, `has_vba`, `raw_properties`, `read_only` (always
`True`), `data_only`. Supports `len()`, iteration, `in`, `wb[name]`,
`wb[index]`, `index(sheet)`, `close()`, and context-manager use. Worksheet
lookups are case-insensitive.

### `ReadOnlyWorksheet`

Properties: `title`/`name`, `sheet_state` (`"visible"`, `"hidden"`,
`"veryHidden"`), `max_row`, `max_column`, `min_row` (1), `min_column` (1),
`dimensions`, `merged_cells`, `hyperlinks`.

Methods: `cell(row, column_or_coord)`, `ws["A1"]`, `ws["A1:C3"]` (tuple of
tuples of cells), `iter_rows(min_row=None, max_row=None, min_col=None,
max_col=None, values_only=False)`, `iter_cols(...)`, `values` (equivalent to
`iter_rows(values_only=True)`), `calculate_dimension()`. Iteration order is
row-major; bounds default to the used range and out-of-range offsets are padded
with `None`.

`merged_cells` exposes `.ranges` (list of `CellRange` objects with `.coord`,
`.min_row`, `.min_col`, `.max_row`, `.min_col`, `min_column`, `max_column`,
`bounds`), iteration, `len`, and `in` (accepts normalised or absolute ranges).

`hyperlinks` returns a list of objects with `.ref`, `.target`, `.location`,
`.display`, `.tooltip`.

### `ReadOnlyCell`

`value`, `row`, `column`, `column_letter`, `coordinate`, `data_type`
(`"n"`, `"s"`, `"b"`, `"d"`, `"f"`), `parent`, `has_style`, `font`, `fill`,
`border`, `alignment`, `protection`, `number_format`. Values are immutable.
Styles are loaded lazily from Rust and cached on the cell.

Cell values map as follows: integers/floats → Python `int`/`float` (all Excel
numbers are parsed as float or int depending on representation), booleans →
`bool`, strings → `str`, dates/datetimes → `datetime.datetime`, time-only →
`datetime.time`, durations → `datetime.timedelta`, errors → error text like
`"#DIV/0!"`, empty → `None`.

---

## Editable workbooks

### `Workbook(write_only=False, *, memory_mode=None, temp_dir=None)`

* Default (`write_only=False`): starts with one sheet named `"Sheet"`.
  `memory_mode` defaults to `"standard"`; `"low_memory"` and
  `"constant_memory"` are allowed for new workbooks (cells are written in
  row-major order at save).
* `write_only=True`: starts empty; `memory_mode` defaults to `"low_memory"`.
  Uses a live `NativeWriter`; worksheets are `WriteOnlyWorksheet` objects.

Properties: `sheetnames`, `worksheets`/`sheets`, `active` (get/set by sheet or
index), `properties` (`DocumentProperties`), `defined_names`
(`DefinedNameDict`), `write_only`, `loaded`, `memory_mode`.

Methods: `create_sheet(title=None, index=None)`, `add_worksheet(name=None)`,
`remove(worksheet)`, `remove_sheet`, `index(worksheet_or_name)`,
`add_format(properties=None, **kwargs) -> Format`, `define_name(name, formula)`,
`save(filename)`, `to_bytes()`, `close()`, context-manager protocol.
`wb[name]`, `wb[index]`, `del wb[name]`, `name in wb`, `len(wb)`, iteration.

Save validation: at least one worksheet and at least one visible worksheet are
required. Editable workbooks can be saved multiple times; write-only workbooks
close after the first successful save. `save` accepts a path, `PathLike` or a
writable binary file-like object.

### `DocumentProperties`

Writable attributes: `title`, `subject`, `creator`, `description`, `keywords`,
`category`, `company`, `manager`, `status` (plus read-only-ish `created`,
`modified`, `last_modified_by`, `application`, `custom_properties` populated
when loading). Native writer emits `DocProperties` for the writable subset.

### `DefinedNameDict`

`dict` subclass mapping defined-name → formula/reference. Assignment validates
non-empty strings; `.add(name, attr_text)` is provided for convenience.
Built-in `_xlnm.*` names are hidden when loading.

---

## Editable worksheets

`Worksheet` (editable) and `WriteOnlyWorksheet` (streaming) share:

* Identity: `title`/`name` (read/write), `sheet_state`, `max_row`,
  `max_column`, `dimensions`.
* XlsxWriter-style zero-based writers: `write(row, col, value, format=None)`,
  `write_row(row, col, data, format=None) -> int`, `write_column(...)`,
  `write_string`, `write_number`, `write_boolean`, `write_formula(row, col,
  formula, format=None, value=None)`, `write_datetime`, `write_blank`,
  `write_url(row, col, url, format=None, string=None, tooltip=None)`,
  `insert_image(row, col, filename, options=None)`,
  `merge_range(first_row, first_col, last_row, last_col, data, format=None)`.
  * `write()` interprets strings starting with `=` as formulas. Use
    `write_string` for literal text.
  * `value=` on `write_formula` is the cached formula result.
  * Image options: `x_scale`/`scale_width`, `y_scale`/`scale_height`,
    `x_offset`, `y_offset`; PNG, JPEG, GIF and BMP sources are supported.
* Sheet setup: `set_column(first_col, last_col, width=None, format=None,
  options=None)` (`options={"hidden": True}`), `set_row(row, height=None,
  format=None, options=None)`, `freeze_panes(row, col=0, top_row=None,
  left_col=None)`, `autofilter(first_row, first_col, last_row, last_col)`,
  `set_tab_color(color)`, `tab_color`, `set_zoom(zoom)`, `set_show_gridlines`,
  `hide_gridlines(option)`, `set_right_to_left`, `set_default_row(height=None,
  hide_unused_rows=False)`, `activate()`.
* Proxies: `sheet_view.showGridLines` / `.zoomScale`,
  `sheet_properties.tabColor`, `auto_filter.ref`, `freeze_panes` (descriptor:
  assign `"A2"`/`None`/tuple or call as a method; compare with strings),
  `merged_cells` (editable variant supports `.add`, `.remove`, `.discard`).

Editable `Worksheet` additionally provides:

* `cell(row, column=None, value=<unset>) -> Cell` (one-based),
  `ws["A1"]`, `ws["A1"]` read/write, `ws["A1:C3"]` read, `del ws["A1"]`,
  `clear_cell(row, column)`.
* `append(iterable, format=None)` (one-based next free row; mappings use row 1
  headers and are validated atomically before writing),
  `append_rows(rows, format=None) -> int`.
* `iter_rows(...)`, `iter_cols(...)`, `values`, iteration over cell rows.
* `merge_cells(range_string=None, start_row=None, start_column=None,
  end_row=None, end_column=None)`, `unmerge_cells(...)`.
* `column_dimensions["A"].width/hidden`, `row_dimensions[1].height/hidden`.
* `set_default_row(height, ...)`.

`WriteOnlyWorksheet` additionally provides `append(iterable, format=None)` and
`append_rows(rows, format=None) -> int`; reading APIs (`ws[...]`, `cell()`
without `value=`, `iter_rows`, `iter_cols`, `values`) raise
`NotImplementedError`. Setting `ws["A1"] = value` or `cell(..., value=...)`
writes immediately.

### `Cell`

Properties: `value`, `row`, `column`, `column_letter`, `coordinate`, `parent`,
`data_type`, `is_date`, `font`, `fill`, `border`, `alignment`, `protection`,
`number_format`, `has_style`, `style_id`. Style properties accept objects or
matching dictionaries. `offset(row=0, column=0)` returns a relative cell.
`repr` is `<Cell 'Sheet'.A1>`.

Assigning a date/time value to an unformatted cell sets a default number
format. Assigning `None` keeps the cell's style and clears the value. Deleting
a cell resets value and style to default.

---

## Styles

### Value objects (openpyxl style)

* `Color(rgb=None)` — normalises to eight-digit `AARRGGBB`; equality/hash with
  `Color` and color strings. `Color.rgb`, `Color.type`.
* `Font(name=None, size=None, bold=False, italic=False, underline=None,
  strike=False, color=None)` — aliases `sz`, `u`, `strikethrough`.
* `PatternFill(patternType=None, fgColor=None, bgColor=None, ...)` — accepts
  `fill_type`, `start_color`, `end_color`, `fg_color`, `bg_color`; properties
  `patternType`/`fill_type`/`pattern`, `fg_color`, `bg_color`.
* `Side(style=None, color=None)`, `Border(left=None, right=None, top=None,
  bottom=None, diagonal=None)` — sides accept `Side` objects or dicts.
* `Alignment(horizontal=None, vertical=None, wrap_text=False, text_rotation=0,
  indent=0, shrink_to_fit=False)` — camelCase aliases `wrapText`,
  `shrinkToFit`, `.rotation`; `255` represents stacked text (`stacked=True`).
* `Protection(locked=True, hidden=False)`.
* `StyleBundle` — full set of the above plus `number_format`; `.copy()`,
  `.to_spec()`.
* `style_from_spec(spec) -> StyleBundle`.

Allowed values are normalised (for example `"vcenter"` → `"center"`,
`"center_across"` → `"centerContinuous"`, numeric border/pattern codes).
Invalid values raise `ValueError`.

### `Format(properties=None, **kwargs)`

XlsxWriter-style reusable format. Accepts a property mapping, keyword
arguments, or a canonical spec (with `font`/`fill`/... sections). Supported
keys: `bold`, `italic`, `underline`, `font_color`, `font_name`, `font_size`,
`font_strikeout`, `num_format`, `bg_color`, `fg_color`, `pattern`, `border`,
`border_color`, `top`/`bottom`/`left`/`right`/`diagonal` (+ `_color`
variants), `align`, `valign`, `text_wrap`, `rotation`, `indent`, `shrink`,
`locked`, `hidden`, `center_across`; `font_outline`/`font_shadow`/`font_family`/
`font_charset`/`font_scheme` are accepted and ignored.

Chainable setters: `set_bold`, `set_italic`, `set_underline`, `set_font_color`,
`set_font_name`, `set_font_size`, `set_font_strikethrough`, `set_num_format`,
`set_bg_color`, `set_fg_color`, `set_pattern`, `set_border`,
`set_border_color`, `set_border_top/bottom/left/right` (+ `_color`),
`set_align`, `set_valign`, `set_text_wrap`, `set_rotation`, `set_indent`,
`set_shrink`, `set_locked`, `set_unlocked`, `set_hidden`.

Inspection/conversion: `to_spec() -> dict`, `key() -> str` (stable JSON cache
key), `copy() -> Format`; read-only attributes `bold`, `italic`, `underline`,
`font_color`, `font_name`, `font_size`, `bg_color`, `fg_color`, `pattern`,
`align`, `valign`, `text_wrap`, `rotation`, `locked`.

`Format` xlsxwriter colour semantics: `bg_color` becomes a solid fill;
patterned fills use `fg_color` as the pattern colour and `bg_color` as the
background. Formats are snapshotted when written to cells.

Canonical style dictionary used internally and accepted by `Format`:

```python
{
  "font": {"name": None, "size": None, "bold": False, "italic": False,
           "underline": None, "strike": False, "color": None},
  "fill": {"pattern": None, "fg_color": None, "bg_color": None},
  "border": {"left": {"style": None, "color": None}, "right": {...},
             "top": {...}, "bottom": {...}, "diagonal": {...}},
  "alignment": {"horizontal": None, "vertical": None, "wrap": False,
                "rotation": 0, "indent": 0, "shrink": False},
  "protection": {"locked": True, "hidden": False},
  "number_format": "General",
}
```

`DEFAULT_STYLE_SPEC`, `spec_key(spec)`, `is_default_spec(spec)` and
`coerce_format_spec(value)` are exported from `ropenpyxl.styles`.

---

## Records and DataFrames

### `iter_excel(source, sheet_name=0, *, header=0, data_only=True, min_row=None, max_row=None, min_col=None, max_col=None, skip_blank_rows=True)`

Generator of dictionaries. Opens its workbook read-only and closes it when
exhausted, closed or garbage-collected.

Header rules:

* `header=0` (default): first row of the selected range provides keys.
* `header=n`: the n-th row (zero-based within the selected range) provides keys.
* `header=None`: keys are Excel column letters (`A`, `B`, ...), all rows are data.
* `header=[...]`: custom keys; extra keys beyond the selected width are trimmed,
  missing ones are filled with `Unnamed: <column index>`.
* Empty/duplicate header values are uniquified (`Unnamed: N`, `_1`, `_2`, ...).
  Numeric header values become strings (`1` → `"1.0"`).
* Rows where every value is `None` are skipped when `skip_blank_rows=True`.

### `read_records(source, sheet_name=0, **kwargs) -> list[dict]`

In-memory variant. `sheet_name=None` returns a dict mapping every sheet name to
its records.

### `read_excel(source, sheet_name=0, **kwargs)`

Alias of `read_records`.

### `write_records(records, target=None, *, sheet_name="Sheet1", header=True, columns=None, memory_mode="low_memory", temp_dir=None) -> bytes | None`

Write mappings or sequences using the streaming writer. Mappings use columns
from `columns` or the first record's keys, with missing keys → empty cells.
Sequences are written as rows; `columns` only writes a header row when
`header=True`. Mixed mapping/sequence streams raise `TypeError`. Returns bytes
when `target is None`, otherwise saves to a path/file-like and returns `None`.

### `read_dataframe(source, sheet_name=0, *, header=0, data_only=True, columns=None, **kwargs)`

Requires pandas (`pip install "ropenpyxl[pandas]"`). Returns a
`pandas.DataFrame` built from `iter_excel`; raises `ImportError` with install
hint if pandas is unavailable.

### `write_dataframe(dataframe, target=None, *, sheet_name="Sheet1", index=False, columns=None, header=True, memory_mode="low_memory") -> bytes | None`

Streams a pandas DataFrame through `write_only` mode. Missing values (`NaN`,
`NaT`, `None`) become empty cells. Requires an object exposing `.columns` and
`.itertuples`.

---

## Utilities (`ropenpyxl.utils` and top-level re-exports)

* `get_column_letter(col_idx)` / `column_index_from_string(letters)` — one-based.
* `coordinate_from_string("A1") -> ("A", 1)`,
  `coordinate_to_tuple("A1") -> (1, 1)`.
* `cell_name(row0, col0) -> "A1"` (zero-based), `xl_range(first_row,
  last_row, first_col, last_col)` (zero-based, XlsxWriter conventions),
  `xl_rows(n) -> "$1:$n"`.
* `parse_range(text) -> (min_row, min_col, max_row, max_col)` (one-based,
  accepts absolute `$` refs, sheet prefixes and reversed ranges).
* `range_to_string(min_row, min_col, max_row, max_col)`.
* `range_boundaries(text) -> (min_col, min_row, max_col, max_row)` (openpyxl
  compatibility).
* `get_column_interval(start, end) -> list[str]`.
* `quote_sheetname(name)`.
* `normalize_color(value) -> "AARRGGBB" | None` (accepts `#RGB`, `RRGGBB`,
  `AARRGGBB`, CSS names, `Color`-like objects).
* `parse_coordinate_arg(row, column)` lives in `ropenpyxl.cell`.
* `DEFAULT_STYLE_SPEC`, `spec_key`, `is_default_spec`, `coerce_format_spec` in
  `ropenpyxl.styles`.

Limits: `MAX_ROW = 1_048_576`, `MAX_COLUMN = 16_384` (also
`ropenpyxl.utils.MAX_ROW/MAX_COL`).

---

## Errors and exceptions

ropenpyxl uses built-in exception types with specific meanings:

| Exception | Raised for |
|---|---|
| `FileNotFoundError` | missing path, missing image file, missing CSV |
| `ValueError` | invalid sheet title, invalid style/coordinate argument, invalid file content/zip, duplicate sheet, all sheets hidden/empty save, string > 32,767 chars, NaN/Inf, cell-limit guard, invalid formula text, unknown format/sheet id in native writer |
| `TypeError` | wrong argument type, unsupported cell value type, invalid flags, mixed records stream |
| `KeyError` | missing worksheet, missing header in mapping append, missing merge |
| `IndexError` | sheet index out of range |
| `NotImplementedError` | reading from write-only worksheets, removing/inserting sheets in write-only mode |
| `OSError` | filesystem failures during open/save, directory passed as file |
| `RuntimeError` | using a closed workbook/reader/writer, cleared iterator source |
| `OverflowError` | negative integer passed to an unsigned native argument, huge int conversion |
| `AttributeError` | writing to read-only cells/sheets |

`ropenpyxl._core.NativeReader`, `NativeWriter`, `NativeRowIterator` and the
module-level helpers are low-level building blocks; most users should use the
high-level API above.
