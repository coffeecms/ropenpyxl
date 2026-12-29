---
title: Architecture — how ropenpyxl combines Rust and Python
description: Inside ropenpyxl — the PyO3/abi3 extension, calamine reader, rust_xlsxwriter writer, style conversion, streaming memory model, copy path and test strategy. Developed by MintSource.
keywords: ropenpyxl architecture, PyO3 abi3, calamine Rust, rust_xlsxwriter, Python Excel Rust extension, MintSource
---

# Architecture

ropenpyxl is designed, built and maintained by
[MintSource](https://mintsource.dev/?utm_source=docs&utm_medium=architecture&utm_campaign=ropenpyxl&utm_content=intro "MintSource — production-ready software")
· [github.com/coffeecms/ropenpyxl](https://github.com/coffeecms/ropenpyxl).

## Overview

```
┌──────────────────────────────────────────────────────────────────────┐
│                           Python package                             │
│  ropenpyxl/__init__.py   public exports                              │
│  workbook.py             Workbook, DocumentProperties                │
│  worksheet.py            Worksheet, WriteOnlyWorksheet, merges, ...  │
│  readonly.py             ReadOnlyWorkbook/Worksheet/Cell, loader     │
│  cell.py                 editable Cell and lazy loading              │
│  styles.py               Format + openpyxl-style objects + canonical │
│  records.py              iter_excel, read/write records, DataFrames,  │
│                          copy_workbook                                │
│  utils.py, cli.py        coordinates/colors, command line            │
└───────────────────────────────┬──────────────────────────────────────┘
                                │ PyO3 / abi3 (Python 3.9+)
┌───────────────────────────────▼──────────────────────────────────────┐
│                      Rust extension: _core                            │
│  reader.rs   NativeReader, NativeRowIterator   (calamine 0.41)       │
│  writer.rs   NativeWriter                       (rust_xlsxwriter 0.107)│
│  style.rs    style dictionaries ↔ Format, calamine Style → Format     │
│  utils.rs    A1 coordinate helpers                                    │
└──────────────────────────────────────────────────────────────────────┘
```

The compiled module is `ropenpyxl._core`, built as a `cdylib` with
`pyo3/abi3-py39` so a single wheel per platform works on CPython 3.9 and newer.

## Reading pipeline

1. `load_workbook(source, read_only=True)` calls `open_native_reader`, which
   resolves a path, bytes or file-like object into a `NativeReader`.
2. Dedicated `calamine::Xlsx` readers are used for `.xlsx`/`.xlsm` so that
   merged ranges, hyperlinks and document properties are available. Other
   formats (`.xlsb`, `.xls`, `.ods`) go through calamine's auto-detecting
   `Sheets` reader.
3. Only workbook metadata is parsed at open time. Worksheets are loaded lazily
   on first access into `SheetCache`:
   * dense cell values (`Range<Data>`),
   * formulas (`Range<String>`),
   * RLE-compressed styles (`StyleRange`, loaded only when a style is queried),
   * merged ranges and hyperlinks,
   * used bounds computed from non-empty values and formula cells.
4. `NativeRowIterator` holds the owning `Py<NativeReader>` and yields one
   `tuple` per row. Each row is built directly from the Rust cache; Python
   never stores a full worksheet matrix. `data_only=False` substitutes formula
   text (prefixed with `=`) for cells that have a formula.
5. `ReadOnlyCell` values and styles are fetched on demand. `has_style` is based
   on a semantic comparison against Excel's default style (Calibri 11, black,
   General format, no fill/border), so inherited default formats do not produce
   false positives.

### Editable loaded workbooks

`load_workbook(source)` (without `read_only`) wraps the same `NativeReader` in
an editable `Workbook`. Each `Worksheet` starts with zero Python `Cell`
objects. Accessing `ws["B2"]` creates a `Cell` whose value and style are loaded
from Rust on first use. Unmodified sheets still use the native row iterator for
`iter_rows(values_only=True)`.

On `save()`:

1. A fresh `NativeWriter("standard")` is created.
2. Each loaded sheet is imported with `NativeWriter.import_sheet`, which copies
   values, cached formula results, cell styles, merges and hyperlinks natively
   without crossing the Python object boundary.
3. Python-side edits are overlaid: cells that are dirty or whose style changed
   are rewritten; new sheets are written from their Python cell model; new
   merges, hyperlinks and images are applied.
4. Workbook properties, user defined names and the active sheet are applied and
   the file is saved. Because a fresh writer is created each time, an editable
   workbook can be saved repeatedly.

## Writing pipeline

`NativeWriter` owns a `rust_xlsxwriter::Workbook`, a table of interned
`Format` objects and a cache from canonical style keys to format ids.

* **Editable `Workbook`** stores cells in Python and builds a writer at save
  time. Sheet properties and column/row settings are applied before cells;
  cells are written in row-major order, which also makes `low_memory` and
  `constant_memory` usable for new editable workbooks.
* **`Workbook(write_only=True)`** owns a live `NativeWriter`; writes go
  straight to Rust. `append_rows(iterable_of_rows)` / `write_rows(...)` cross
  the FFI boundary once for an entire block and iterate Python rows inside
  Rust. Strings are borrowed from Python objects for the duration of the call.
* **Memory modes:** `standard` adds normal in-memory worksheets; `low_memory`
  and `constant_memory` use rust_xlsxwriter's temp-file row spools. Rows in
  those modes must be written in non-decreasing row order. Low-memory modes
  reduce peak RSS to roughly one row plus compressed output.
* **Formats:** Python produces a canonical style dictionary:
  `{"font": {...}, "fill": {...}, "border": {...}, "alignment": {...},
  "protection": {...}, "number_format": "..."}`. `styles.Format` caches its
  JSON key; `NativeWriter.intern_format(key, spec)` builds a
  `rust_xlsxwriter::Format` once and returns an integer id reused for every
  cell using that style.
* **Dates:** Python `date`, `datetime`, `time` and `timedelta` values are
  converted to Excel serial numbers. A default number format is attached when
  the caller does not supply one (editable cells also record the matching
  `number_format` in the Python cell model, like openpyxl).
* **Formulas:** Strings beginning with `=` are written as formulas by the
  value-writing APIs; `write_string()` forces a literal. `write_formula(...,
  value=cached)` stores a cached result. `NativeWriter.import_sheet` carries
  cached results across when copying.

## Style conversion

`src/style.rs` has two conversion directions:

* **calamine `Style` → canonical Python dict**: used by `get_style` and lazy
  cell loading. Colors become eight-digit ARGB strings (`FFRRGGBB`), solid-fill
  background placeholders are suppressed, and default styles are recognised by
  `is_effectively_default`.
* **canonical dict / calamine `Style` → `rust_xlsxwriter::Format`**: used for
  Python-authored formats and native workbook copy. Formula:
  * `set_align` is called separately for horizontal and vertical alignment;
  * rotation values 91–180 are converted to rust_xlsxwriter's negative angle
    convention, 255/270 means stacked text;
  * border sides map to rust_xlsxwriter's border enum;
  * solid fills write the visible color as `fgColor`; background color is only
    emitted for patterned fills.

rust_xlsxwriter applies Excel's own compatibility rules when writing: for
example `indent > 0` with centre/justify horizontal alignment is normalised to
left, and `shrink_to_fit` is disabled together with `wrap_text`. This is the
only intentional style normalisation in the copy path.

## Copy path

`copy_workbook(source, target=None, ...)` opens a `NativeReader` and a fresh
`NativeWriter("standard")`, calls `import_sheet` for every sheet, copies
document properties and user defined names, and saves to a path, file object or
returns bytes. `_xlnm._FilterDatabase` is skipped because rust_xlsxwriter
rejects reserved built-in names and manages its own AutoFilter metadata.

For macro-enabled workbooks, `preserve_vba=True` performs a byte-for-byte file
copy when the source is a path, preserving macros, charts and every other part
that the structured copy does not model.

## Caching and memory

* `NativeReader.cache` stores loaded `SheetCache`s. Closing a reader (or using
  it as a context manager) clears the cache and drops file handles immediately;
  this matters on Windows where open handles block file deletion.
* `ReadOnlyWorkbook` closes automatically when used in a `with` statement;
  `iter_excel` closes its workbook in a `finally` block, including when the
  generator is explicitly closed.
* `NativeWriter` consumes its inner workbook on `save()`/`to_bytes()` and
  raises `RuntimeError` on further use.
* Low-memory write modes spool rows to temporary files (under `temp_dir` when
  provided) which rust_xlsxwriter removes after saving.

## Safety and failure behaviour

* Rust code contains no `unsafe`; all FFI bridging is generated by PyO3.
* No `unwrap()`/`expect()` is used on fallible spreadsheet input paths.
* Calamine's `MAX_CELLS` guard (100M cells) turns pathologically sparse dense
  ranges into a clean `ValueError`, avoiding multi-gigabyte allocations.
* Saving errors after a native consume render the writer unusable and raise an
  exception; editable workbooks remain reusable because each save builds a new
  native writer.
* No macros, formulas or external links are executed or resolved by the
  library. Formulas and hyperlinks are stored as inert OOXML data.

## Test strategy

| Layer | Files | Focus |
|---|---|---|
| Public API & utilities | `test_01_api_and_utils.py` | exports, coordinates, ranges, colors |
| Native reader | `test_02_reader.py` | formats, formulas, styles, laziness, sources |
| Styles | `test_03_styles.py` | Format mapping, openpyxl-style objects, specs |
| Editable writer | `test_04_writer_basic.py` | cells, merges, dimensions, sheet settings |
| Formatting round-trip | `test_05_format_roundtrip.py` | openpyxl verification of fonts/fills/borders/alignment/links/images |
| Loaded editing | `test_06_modify_loaded.py` | preservation + overlays + data_only |
| Streaming writer | `test_07_write_only.py` | memory modes, append, restrictions |
| Errors & boundaries | `test_08_errors_and_edge.py` | validation, corrupt input, limits |
| Records & pandas | `test_09_records_and_highlevel.py` | iter_excel/read/write records/copy/DataFrame |
| CLI | `test_10_cli.py` | all subcommands and error exits |
| Interop | `test_11_interop.py` | cell-by-cell openpyxl comparisons, xlsxwriter, ODS |
| Performance & concurrency | `test_12_performance_and_concurrency.py` | streaming memory, threads, RSS |
| Security robustness | `test_13_security_robustness.py` | zip-slip, zip bombs, XXE, control chars |
| Property-based | `test_14_property_based.py` | Hypothesis round-trips |
| Packaging | `test_15_packaging.py` | metadata, assets, docs, workflows, version consistency |

Fixtures in `tests/assets/` are regenerated deterministically by
`python scripts/generate_assets.py`.
