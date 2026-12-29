---
title: Migration guide — openpyxl and XlsxWriter to ropenpyxl
description: Move from openpyxl or XlsxWriter to ropenpyxl. API equivalents, code examples, differences and documented limitations for the Rust-powered Python Excel library developed by MintSource.
keywords: openpyxl alternative, XlsxWriter alternative, migrate openpyxl, ropenpyxl migration, Rust Excel Python, MintSource
---

# Migration guide

ropenpyxl is developed by
[MintSource](https://mintsource.dev/?utm_source=docs&utm_medium=migration&utm_campaign=ropenpyxl&utm_content=intro "MintSource software studio") ·
source code at [github.com/coffeecms/ropenpyxl](https://github.com/coffeecms/ropenpyxl).

## From openpyxl

### Reading

| openpyxl | ropenpyxl |
|---|---|
| `load_workbook(path, read_only=True)` | `load_workbook(path, read_only=True)` — same signature keywords |
| `wb.sheetnames` | `wb.sheetnames` |
| `wb["Sheet"]`, `wb[0]`, `wb.worksheets` | identical |
| `ws.max_row`, `ws.max_column`, `ws.dimensions` | identical |
| `ws.iter_rows(values_only=True)` | identical, backed by a Rust iterator |
| `ws.iter_cols(values_only=True)` | identical (columns are gathered in Python) |
| `ws.values` | identical |
| `ws["A1"].value`, `ws.cell(1, 1).value` | identical |
| `ws["A1:C3"]` | tuple of tuples of cells |
| `cell.font.bold`, `.fill.fgColor.rgb`, `.border.left.style`, `.alignment.horizontal`, `.number_format`, `.protection.locked` | identical property names |
| `ws.merged_cells.ranges` | identical (`.coord`, `.min_row`, `.min_col`, ...) |
| `wb.properties.title`, `.creator`, `.subject`, ... | identical attribute names |
| `wb.defined_names` | dict-like; filter-generated `_xlnm._FilterDatabase` is hidden |
| `data_only=True` | cached formula results |
| `load_workbook(..., read_only=False)` | editable loaded workbook; styles/values load lazily |
| `wb.close()`, `with load_workbook(...) as wb:` | identical |

Read-only differences:

* A `ReadOnlyWorksheet` allows accessing cells outside the used range; they
  return `None` without expanding dimensions.
* `ReadOnlyCell.font` etc. are read-only snapshots; mutating them is not
  supported (use an editable workbook).
* Calamine does not return theme/indexed colors; explicit RGB colors survive.
  `Alignment.text_rotation` is exposed through `.rotation` / `.stacked` as
  well (255 means stacked).

### Writing

| openpyxl | ropenpyxl |
|---|---|
| `Workbook()` default sheet `"Sheet"` | identical |
| `wb.active`, `wb.create_sheet(title, index)`, `wb.remove(ws)` | identical (index beyond end appends) |
| `ws["A1"] = value`, `cell = ws.cell(row, col, value)` | identical |
| `ws.append(iterable)` / mapping append using row 1 headers | identical |
| `ws.merge_cells("A1:C1")`, `unmerge_cells` | identical |
| `ws.freeze_panes = "A2"` | identical; also callable as `ws.freeze_panes(1, 0)` for XlsxWriter style |
| `ws.auto_filter.ref = "A1:D10"` | identical |
| `ws.column_dimensions["A"].width = 24`, `ws.row_dimensions[1].height = 28` | identical |
| `ws.sheet_view.showGridLines = False`, `ws.sheet_properties.tabColor = "FF0000"` | identical |
| `ws.sheet_state = "hidden"` / `"veryHidden"` | identical |
| `cell.font = Font(...)`, `.fill = PatternFill(...)`, `.border = Border(...)` | identical |
| `ws.write_url` (row/col zero-based) | XlsxWriter-style helper is also available |
| `wb.save(path_or_filelike)` | identical, plus `wb.to_bytes()` |
| `wb.properties.*` | supported writable subset: title, subject, creator, description, keywords, category, company, manager, status |
| `wb.defined_names.add(...)` or dict assignment | `wb.defined_names["Name"] = "Sheet!$A$1"` |

Key implementation differences:

* **Write-only mode** is `Workbook(write_only=True)`; it starts with no sheets,
  just like openpyxl. `append` and `append_rows` write directly to Rust.
  Reading cells back from a write-only worksheet raises `NotImplementedError`.
* **Style objects are snapshots.** `cell.font.bold = True` mutates the cell's
  current style; `ws.cell(...).font = Font(...)` replaces it.
* **Merged cells:** values in non-top-left cells are ignored when a new sheet
  is saved. `write_only` `merge_range` on low-memory modes works, but worksheet
  options should be set before data rows.
* **Low-memory row order:** in `low_memory`/`constant_memory`, rows must be
  written in order; writes to already-flushed rows are ignored (rust_xlsxwriter
  prints a diagnostic). Prefer `standard` for random-access patterns.
* **Dates** receive a default number format when the cell was unformatted
  (`yyyy-mm-dd`, `yyyy-mm-dd hh:mm:ss`, `hh:mm:ss`, `[h]:mm:ss`), matching
  openpyxl's display behaviour.
* **Style persistence on loaded workbooks:** when saving an edited loaded
  workbook, values, formulas, styles, merges, hyperlinks, sheet visibility,
  defined names and core document properties are written. Charts, images,
  pivot tables, conditional formatting, data validation, comments, column widths
  and freeze panes are not preserved by the editable path. Use `copy_workbook`
  for a native copy, or `preserve_vba=True` for a byte-identical file copy when
  macros/charts must survive.
* **Adding a merge to a loaded workbook** re-applies all merges; top-left cell
  text/styles are loaded from the source automatically. Removing a merge keeps
  the former top-left content as a normal cell.
* `keep_vba`, `keep_links`, `rich_text` parameters are accepted for signature
  compatibility but are not re-emitted by the editable save path. `keep_vba`
  alone does not convert the file into a macro-enabled copy; use
  `copy_workbook(src, dst, preserve_vba=True)`.

### Quick conversion example

```python
# openpyxl
from openpyxl import load_workbook
wb = load_workbook("in.xlsx")
ws = wb.active
ws["B2"] = "=SUM(B3:B10)"
ws["B2"].font = Font(bold=True)
wb.save("out.xlsx")

# ropenpyxl (same code with two import changes)
import ropenpyxl as rp
from ropenpyxl.styles import Font
wb = rp.load_workbook("in.xlsx")
ws = wb.active
ws["B2"] = "=SUM(B3:B10)"
ws["B2"].font = Font(bold=True)
wb.save("out.xlsx")
```

---

## From XlsxWriter

XlsxWriter is write-only; ropenpyxl supports the same zero-based `write_*` API
on both editable and write-only worksheets.

| XlsxWriter | ropenpyxl |
|---|---|
| `xlsxwriter.Workbook(path, {"constant_memory": True})` | `ropenpyxl.Workbook(write_only=True, memory_mode="constant_memory")` |
| `xlsxwriter.Workbook(path)` | `ropenpyxl.Workbook(write_only=True, memory_mode="standard")` |
| `wb.add_worksheet("Name")` | identical |
| `wb.add_format({...})` | identical (common properties) |
| `fmt.set_bold().set_num_format(...)` | identical chainable setters |
| `ws.write(row, col, value, fmt)` | identical |
| `ws.write_row`, `write_column`, `write_string`, `write_number`, `write_boolean`, `write_formula`, `write_datetime`, `write_blank`, `write_url` | identical argument order |
| `ws.merge_range(r1, c1, r2, c2, text, fmt)` | identical |
| `ws.set_column(first, last, width, fmt, {"hidden": True})` | identical |
| `ws.set_row(row, height, fmt, {"hidden": True})` | identical |
| `ws.freeze_panes(row, col)` | identical (also assignable as `"A2"`) |
| `ws.autofilter(...)` | identical (also `ws.auto_filter.ref = ...`) |
| `ws.insert_image(row, col, path, {"x_scale": ..., "x_offset": ...})` | identical |
| `ws.set_tab_color`, `set_zoom`, `hide_gridlines`, `set_default_row`, `set_right_to_left` | identical names |
| `wb.set_properties({...})` | `wb.properties.title = ...` etc. |
| `wb.define_name(name, formula)` | identical |
| `wb.close()` | `wb.save(path)` / `wb.to_bytes()` (or `wb.save(file_like)`) |

Additional ropenpyxl capabilities: reading, `append_rows` bulk loading, styles
on editable sheets, images and hyperlinks through the same API, and
`copy_workbook`.

Not implemented from XlsxWriter (v1.0): charts, conditional formatting, data
validation, sparklines, tables, comments/notes, cell protection toggles,
pivot tables and custom XML. File creation with those features should continue
to use XlsxWriter until they are added.

---

## From pandas / csv

```python
import ropenpyxl as rp

records = rp.read_records("input.xlsx", "Sheet1", header=0)  # list[dict]
rp.write_records(records, "normalized.xlsx")

df = rp.read_dataframe("input.xlsx", "Sheet1")
rp.write_dataframe(df, "from_df.xlsx", index=False)
```

CSV can be handled with `ropenpyxl export-csv` / `ropenpyxl import-csv`; import
infers integers, floats and booleans, leaves unsafe oversized integers as text,
and preserves leading/trailing spaces as text.
