# ropenpyxl

[![GitHub repository](https://img.shields.io/badge/GitHub-coffeecms%2Fropenpyxl-181717?logo=github&logoColor=white)](https://github.com/coffeecms/ropenpyxl)
[![Built by MintSource](https://img.shields.io/badge/Built%20by-MintSource-1F7A8C)](https://mintsource.dev/?utm_source=github&utm_medium=readme&utm_campaign=ropenpyxl&utm_content=badge)
[![Python 3.9+](https://img.shields.io/badge/Python-3.9%2B-3776AB?logo=python&logoColor=white)](https://www.python.org/)
[![Rust powered](https://img.shields.io/badge/Rust-calamine%20%2B%20rust__xlsxwriter-B7410E?logo=rust&logoColor=white)](https://github.com/coffeecms/ropenpyxl)
[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](https://github.com/coffeecms/ropenpyxl/blob/main/LICENSE)

**ropenpyxl is an ultra-fast Rust-powered Excel library for Python — a
high-performance alternative to openpyxl and XlsxWriter.** It reads `.xlsx`,
`.xlsm`, `.xlsb`, `.xls` and `.ods` workbooks with
[`calamine`](https://crates.io/crates/calamine), writes `.xlsx` with
[`rust_xlsxwriter`](https://crates.io/crates/rust_xlsxwriter), and exposes a
Pythonic API familiar to both **openpyxl** and **XlsxWriter** users.

**Developed and maintained by [MintSource](https://mintsource.dev/?utm_source=github&utm_medium=readme&utm_campaign=ropenpyxl&utm_content=intro "MintSource — independent software studio building production-ready Rust, Go and PostgreSQL software")** ·
**Source code: [github.com/coffeecms/ropenpyxl](https://github.com/coffeecms/ropenpyxl "ropenpyxl on GitHub")**

```python
import ropenpyxl as rp

# Streaming write: one million cells in roughly one second on a laptop CPU
wb = rp.Workbook(write_only=True)
ws = wb.add_worksheet("Sales")
ws.append(["Region", "Revenue"])
ws.append_rows((["North", 1250.5], ["South", 890.25]))
wb.save("sales.xlsx")

# Streaming read: rows arrive as Python tuples, one row at a time
with rp.load_workbook("sales.xlsx", read_only=True) as wb:
    for row in wb["Sales"].iter_rows(values_only=True):
        print(row)
```

## Developed by MintSource

ropenpyxl is built in-house by the **[MintSource](https://mintsource.dev/?utm_source=github&utm_medium=readme&utm_campaign=ropenpyxl&utm_content=developer_section "MintSource software studio")** team, an independent software studio that designs, develops and supports production-ready source code on **Rust, Go and PostgreSQL 19**. Every product is written, documented and maintained by the same engineers who support it.

* **Project home:** [coffeecms/ropenpyxl on GitHub](https://github.com/coffeecms/ropenpyxl) — MIT-licensed source, issues and release notes.
* **Studio:** [mintsource.dev](https://mintsource.dev/?utm_source=github&utm_medium=readme&utm_campaign=ropenpyxl&utm_content=studio "MintSource — production-ready scripts, app source code, themes and plugins") — about the team, engineering standard and catalogue.
* **Rust software by MintSource:** [Rust Projects & Libraries](https://mintsource.dev/categories/rust-projects-libraries?utm_source=github&utm_medium=readme&utm_campaign=ropenpyxl&utm_content=rust_catalogue "Rust projects and libraries built by MintSource") — production-ready Rust source code from the same studio.
* **Custom development:** [MintSource Jobs & Services](https://mintsource.dev/jobs?utm_source=github&utm_medium=readme&utm_campaign=ropenpyxl&utm_content=services "Hire MintSource for fixed-price Rust and backend development") — fixed-price services and custom Rust/Python engineering briefs.

---

## Why ropenpyxl?

| | openpyxl | XlsxWriter | **ropenpyxl** |
|---|---|---|---|
| Read `.xlsx` / `.xlsm` / `.xlsb` / `.xls` / `.ods` | `.xlsx`/`.xlsm` only | no | **yes** (calamine) |
| Fast streaming reader | read-only XML mode | n/a | **native Rust iterator** |
| Fast streaming writer | write-only Python loop | constant-memory option | **native Rust bulk rows** |
| Low-memory write modes | limited | constant memory | **standard / low_memory / constant_memory** |
| Preserve cell styles on copy | manual | no | **yes** (fonts, fills, borders, alignment, number formats, protection) |
| Preserve formulas with cached results | partly | writes caches | **yes** |
| Merged cells, hyperlinks, defined names, document properties | yes | yes | **yes** |
| AutoFilter, freeze panes, images, tab colours, row/column sizes | yes | yes | **yes** |
| Records / DataFrame helpers + CLI | third-party | no | **built in** |
| Compile-time safety, no C runtime beyond Python | Python | Python | **Rust + abi3 wheels** |

### Measured performance (not marketing numbers)

Published benchmark, 100,000 rows × 10 columns = **1,000,000 cells**, Windows 11,
Python 3.11.2, openpyxl 3.1.5, XlsxWriter 3.2.9, ropenpyxl 1.0.0:

| Operation | ropenpyxl | Baseline | Speed-up | RSS before → after (MB) |
|---|---:|---:|---:|---|
| Write (streaming) | **0.71 s** | XlsxWriter `constant_memory` 6.93 s | **9.8×** | 68 → 68 MB vs 69 → 73 MB |
| Write (streaming) | **0.71 s** | openpyxl `write_only` 6.21 s | **8.8×** | 68 → 68 MB vs 73 → 92 MB |
| Write (streaming) | **0.71 s** | openpyxl default 7.31 s | **10.4×** | 68 → 68 MB vs 92 → 300 MB |
| Read (streaming) | **1.20 s** | openpyxl `read_only` 5.67 s | **4.7×** | 98 → 96 MB vs 96 → 114 MB |
| Read (streaming) | **1.20 s** | openpyxl default 8.81 s | **7.4×** | 98 → 96 MB vs 98 → 479 MB |

**Honesty note:** the original brief hoped for a universal 20–50× speed-up. In our
own end-to-end Python benchmark we measured **4.7×–10.4×** against the baselines
above (about 0.83 M read cells/s and 1.42 M written cells/s). The largest wins are
memory-related: openpyxl's default in-memory mode grew RSS to ~479 MB while
ropenpyxl stayed flat around 96–98 MB. Parsing and zip compression are native in
both cases, so a 20–50× end-to-end factor is not something we can honestly claim
on this workload. We publish the full raw numbers and the script so you can
reproduce or refute them on your hardware:

* [`benchmarks/results/latest.md`](https://github.com/coffeecms/ropenpyxl/blob/main/benchmarks/results/latest.md)
* [`benchmarks/benchmark.py`](https://github.com/coffeecms/ropenpyxl/blob/main/benchmarks/benchmark.py)

Tips for maximum throughput: use `load_workbook(..., read_only=True)` and
`iter_rows(values_only=True)` / `iter_excel`; for writes use
`Workbook(write_only=True)` with `append_rows()` / `write_row()` and avoid
per-cell Python loops.

---

## Installation

```bash
pip install ropenpyxl
```

Pre-built abi3 wheels target CPython 3.9+ on Windows, macOS and Linux. If no wheel
matches your platform, building from source needs Rust 1.89+ and Python 3.9+:

```bash
pip install maturin
pip install .
# development (editable) install:
pip install -e . --no-build-isolation
```

Optional extras:

```bash
pip install "ropenpyxl[pandas]"     # DataFrame adapters
pip install "ropenpyxl[dev]"        # test/build tooling
pip install "ropenpyxl[benchmark]"  # benchmark dependencies
```

---

## Quick start

### 1. Stream a large workbook to disk

```python
import ropenpyxl as rp

wb = rp.Workbook(write_only=True, memory_mode="low_memory")
ws = wb.add_worksheet("Orders")
header = wb.add_format({"bold": True, "bg_color": "#102A43", "font_color": "#FFFFFF"})
money = wb.add_format({"num_format": "#,##0.00"})

ws.set_column(0, 0, 10)
ws.freeze_panes(1, 0)                 # before data in low-memory modes
ws.append(["Order ID", "Customer", "Revenue"], format=header)
ws.append_rows(
    ([i, f"Customer {i:06d}", i * 1.25] for i in range(1, 100_001))
)
ws.set_column(2, 2, 14, money)
wb.save("orders.xlsx")
```

Modes:

| `memory_mode` | Backing store | Notes |
|---|---|---|
| `standard` | RAM | default for editable `Workbook()`; random-access writes |
| `low_memory` | temp file, shared strings | default for `write_only=True`; rows written in order |
| `constant_memory` | temp file, inline strings | smallest memory, rows written in order, larger files for repeated strings |

In low-memory modes, worksheet-level options (`set_column`, `set_row`,
`freeze_panes`, `autofilter`) must be applied **before** writing rows in those
rows; writes to a previously flushed row are ignored by the underlying engine.

### 2. Stream-read without materialising a workbook

```python
import ropenpyxl as rp

with rp.load_workbook("orders.xlsx", read_only=True, data_only=True) as wb:
    print(wb.sheetnames)
    sheet = wb["Orders"]
    print(sheet.dimensions)
    for order_id, customer, revenue in sheet.iter_rows(min_row=2, values_only=True):
        ...
```

* `data_only=False` (default) returns formulas such as `"=SUM(A1:A3)"`.
* `data_only=True` returns cached formula results.
* `iter_rows`, `iter_cols` and `.values` stream directly from Rust; Python
  materialises one row at a time.
* Styles load lazily per accessed cell: `sheet["A1"].font.bold`,
  `.fill.fgColor.rgb`, `.border.left.style`, `.alignment.horizontal`,
  `.number_format`, `.protection.locked`.
* `sheet.merged_cells.ranges`, `sheet.hyperlinks`, `wb.defined_names`,
  `wb.properties` are available.

### 3. Edit a workbook (openpyxl-style)

```python
import ropenpyxl as rp
from ropenpyxl.styles import Font, PatternFill

wb = rp.load_workbook("orders.xlsx")       # editable, lazy Python cells
ws = wb["Orders"]
ws["B2"] = "Updated customer"              # untouched cells keep their style
ws["C2"].font = Font(bold=True, color="red")
ws["D2"].fill = PatternFill("solid", fgColor="#FFF3CD")
ws["D2"] = "=C2*2"
ws["A1"].font.bold = True
new = wb.create_sheet("Summary")
new["A1"] = "=SUM(Orders!C2:C100001)"
wb.save("orders_edited.xlsx")
```

Existing formulas, cell styles, merged ranges, hyperlinks and sheet visibility
are preserved for untouched cells. `load_workbook(..., data_only=True)` +
`save()` writes cached values instead of formulas, mirroring openpyxl.

### 4. Formats and cell styles

```python
fmt = wb.add_format({
    "bold": True,
    "italic": True,
    "font_color": "#FFFFFF",
    "bg_color": "#1F7A8C",
    "align": "center",
    "valign": "vcenter",
    "text_wrap": True,
    "border": 1,
    "border_color": "#D9E2EC",
    "num_format": "#,##0.00",
})
ws.write(0, 0, "Total", fmt)
ws.write_formula(1, 0, "=SUM(A2:A10)", fmt, value=42)
ws.merge_range(2, 0, 2, 3, "Merged banner", fmt)
ws.write_url(3, 0, "https://example.com", fmt, "Example", "Tooltip")
ws.insert_image(5, 0, "logo.png", {"x_scale": 0.5, "y_scale": 0.5})
```

Both styles of authoring are supported on the same worksheet:

```python
ws["B2"].font = Font(name="Arial", size=12, bold=True, underline="single", color="#112233")
ws["B2"].fill = PatternFill("solid", fgColor="#FFFF00")
ws["B2"].border = Border(left=Side("thin", "red"), bottom=Side("double"))
ws["B2"].alignment = Alignment(horizontal="center", wrap_text=True)
ws["B2"].protection = Protection(locked=False, hidden=True)
ws["B2"].number_format = "#,##0.00"
```

`Format` setters are chainable: `fmt.set_bold().set_italic().set_num_format("0.00%")`.
Formats are snapshotted when written, so later mutations only affect subsequent
writes (XlsxWriter semantics).

### 5. Records, pandas and copy

```python
import ropenpyxl as rp

records = rp.read_records("orders.xlsx", sheet_name="Orders", header=0)
first = next(rp.iter_excel("orders.xlsx", 0))          # lazy streaming
rp.write_records(records, "copy.xlsx")

# pandas is optional
df = rp.read_dataframe("orders.xlsx", "Orders")
rp.write_dataframe(df, "from_pandas.xlsx", index=False)

# Native round-trip copy preserving styles, formulas, merges, links, sheet state
rp.copy_workbook("styled.xlsx", "styled_copy.xlsx")
```

`copy_workbook(..., preserve_vba=True)` copies `.xlsm` files byte-for-byte so
macros and every other OOXML part stay intact. For path sources only.

To avoid CSV formula injection, `read_records` never evaluates formulas; use
`write_string()` or `write_records` for untrusted text.

### 6. Command line

```bash
ropenpyxl info workbook.xlsx [--json]
ropenpyxl convert source.xlsx output.xlsx [--data-only] [--no-styles]
ropenpyxl export-csv workbook.xlsx output.csv [--sheet NAME|INDEX] [--formulas]
ropenpyxl import-csv data.csv output.xlsx [--sheet NAME] [--no-header]
python -m ropenpyxl --version
```

---

## Compatibility and limitations

**Read formats:** `.xlsx`, `.xlsm`, `.xlsb`, `.xls`, `.ods` and in-memory
`bytes`/`bytearray`/binary file-like objects. Cell styles, merged ranges,
hyperlink metadata and document properties are extracted for OpenXML `.xlsx` /
`.xlsm`; other formats expose their values and formulas through calamine.

**Write format:** `.xlsx` (OOXML). Writing `.xlsm` with new VBA is not supported;
use `copy_workbook(..., preserve_vba=True)` or inject a `vbaProject.bin` through
rust_xlsxwriter directly.

Known boundaries:

* Reading a worksheet whose dense bounding box exceeds calamine's 100M-cell
  safety limit (for example cells at both `A1` and `XFD1048576`) raises
  `ValueError` instead of exhausting memory. Writes of the full Excel grid are
  supported.
* Re-saving an edited loaded workbook preserves values, formulas, cell styles,
  merged ranges, hyperlinks, defined names, sheet visibility and core document
  properties. Charts, images, pivot tables, data validations, conditional
  formats, comments, column widths and freeze panes are **not** reconstructed by
  the editable load/save path because calamine does not expose them. They are
  preserved with `copy_workbook(..., preserve_vba=True)` (byte copy) or by
  producing the file directly with `Workbook`.
* In editable copy, one combination is normalised by rust_xlsxwriter following
  Excel's own rules: `indent > 0` with centre/justified horizontal alignment is
  written as left-aligned, and `shrink_to_fit` is dropped when `wrap_text` is
  also set.
* Timezone-aware datetimes are stored as naive wall-clock values (Excel has no
  timezone concept). Datetime precision is milliseconds through rust_xlsxwriter.
* Excel stores all numbers as IEEE-754 doubles; integers with more than 15
  significant digits lose precision just as they do in Excel itself.
* Formula syntax is stored verbatim; the library does not evaluate formulas.
  `data_only=True` reads whatever cached result the producing application wrote.
* VBA projects, rich text runs and external links are not re-emitted by the
  editable save path.

See [`docs/migration.md`](https://github.com/coffeecms/ropenpyxl/blob/main/docs/migration.md) for detailed openpyxl / XlsxWriter
mapping and [`docs/architecture.md`](https://github.com/coffeecms/ropenpyxl/blob/main/docs/architecture.md) for internals.

---

## Testing and quality

* **700+ test cases** across 15 files: API/utility units, reader, styles, writer,
  round-trip formatting, editable load/save, write-only streaming, error/edge
  cases, records/pandas, CLI, interoperability with openpyxl and XlsxWriter,
  performance/concurrency, security robustness, Hypothesis property-based tests
  and packaging checks.
* Rust unit tests: `cargo test`.
* Lints: `cargo fmt --check`, `cargo clippy --all-targets -- -D warnings`.
* Python: `pytest -q`, optional coverage with `pytest --cov=ropenpyxl --cov-branch`.
* Benchmark: `python benchmarks/benchmark.py` (or `--quick`).

```bash
cargo fmt --check
cargo clippy --all-targets -- -D warnings
cargo test
python -m pytest -q
python scripts/check_release.py
```

---

## Publishing

The repository is ready for GitHub and PyPI:

* `pyproject.toml` with PEP 621 metadata, classifiers, MintSource developer links, SEO keywords, extras, scripts and maturin config.
* `.github/workflows/ci.yml` — lint, Rust tests, editable wheel build and pytest on Windows, Linux and macOS with Python 3.9–3.13.
* `.github/workflows/release.yml` — builds abi3 wheels + sdist on tag push and publishes to PyPI via trusted publishing.
* `.github/workflows/docs.yml` — builds the MkDocs site with strict validation and deploys it to GitHub Pages with `sitemap.xml` and `robots.txt`.
* [`PUBLISHING.md`](https://github.com/coffeecms/ropenpyxl/blob/main/PUBLISHING.md) — step-by-step checklist for GitHub (`coffeecms/ropenpyxl`) and PyPI, trusted publisher setup, TestPyPI dry run, repository SEO settings and manual upload commands.

Repository home: **<https://github.com/coffeecms/ropenpyxl>** · Developer:
**[MintSource](https://mintsource.dev/?utm_source=github&utm_medium=readme&utm_campaign=ropenpyxl&utm_content=publishing "MintSource software studio")**.
No API tokens or secrets are committed.

---

## Frequently asked questions (FAQ)

### Is ropenpyxl faster than openpyxl and XlsxWriter?

Yes on our published 1,000,000-cell benchmark. Streaming writes were **9.8×
faster than XlsxWriter `constant_memory`**, **8.8× faster than openpyxl
`write_only`** and **10.4× faster than openpyxl's default writer**. Streaming
reads were **4.7× faster than openpyxl `read_only`** and **7.4× faster than
openpyxl's default loader**, while memory stayed flat. See
[`benchmarks/results/latest.md`](https://github.com/coffeecms/ropenpyxl/blob/main/benchmarks/results/latest.md)
and run `python benchmarks/benchmark.py` on your own data.

### Can ropenpyxl replace openpyxl or XlsxWriter in my project?

For the common workflows covered here — streaming read/write, cell styles,
formulas, merged cells, hyperlinks, images, Autofilter, freeze panes, document
properties, records and pandas DataFrames — yes. See the
[migration guide](https://github.com/coffeecms/ropenpyxl/blob/main/docs/migration.md)
for equivalent APIs and the documented gaps (charts, pivot tables, conditional
formatting and editable preservation of layout objects are not implemented in
v1.0).

### Which Excel formats does ropenpyxl support?

Reading: `.xlsx`, `.xlsm`, `.xlsb`, `.xls` and `.ods` via calamine. Writing:
`.xlsx` via rust_xlsxwriter, plus byte-identical `.xlsm` copying through
`copy_workbook(..., preserve_vba=True)` when the source is a filesystem path.

### Is ropenpyxl free for commercial use?

Yes. ropenpyxl is open-source software under the **MIT License**. If you need
commercial custom development, an audit or a production SLA, you can hire the
studio behind it through
[MintSource Jobs & Services](https://mintsource.dev/jobs?utm_source=github&utm_medium=readme&utm_campaign=ropenpyxl&utm_content=faq "MintSource Jobs & Services").

### Who develops ropenpyxl?

ropenpyxl is developed and maintained by
**[MintSource](https://mintsource.dev/?utm_source=github&utm_medium=readme&utm_campaign=ropenpyxl&utm_content=faq "MintSource — independent software studio")**,
an independent software studio building production-ready code on Rust, Go and
PostgreSQL. The source code and issue tracker live at
**[github.com/coffeecms/ropenpyxl](https://github.com/coffeecms/ropenpyxl)**.

---

## Development, support and MintSource

**ropenpyxl is developed by [MintSource](https://mintsource.dev/?utm_source=github&utm_medium=readme&utm_campaign=ropenpyxl&utm_content=dev_support "MintSource — production-ready software built in-house")**,
an independent software studio that designs, builds and maintains its own
scripts, app source code, themes, plugins and graphics. No third-party resale,
no anonymous uploads: the team that writes the code supports it.

| Need | Where to go |
|---|---|
| Source code, releases, issues | [github.com/coffeecms/ropenpyxl](https://github.com/coffeecms/ropenpyxl) |
| Bug reports and feature requests | [GitHub Issues](https://github.com/coffeecms/ropenpyxl/issues) |
| Contributing | [CONTRIBUTING.md](https://github.com/coffeecms/ropenpyxl/blob/main/CONTRIBUTING.md) |
| MintSource studio and catalogue | [mintsource.dev](https://mintsource.dev/?utm_source=github&utm_medium=readme&utm_campaign=ropenpyxl&utm_content=links "MintSource software studio") |
| Rust projects & libraries by MintSource | [mintsource.dev/categories/rust-projects-libraries](https://mintsource.dev/categories/rust-projects-libraries?utm_source=github&utm_medium=readme&utm_campaign=ropenpyxl&utm_content=rust_catalogue) |
| Custom Rust / Python engineering | [MintSource Jobs & Services](https://mintsource.dev/jobs?utm_source=github&utm_medium=readme&utm_campaign=ropenpyxl&utm_content=services) |
| Commercial support & contact | [Contact MintSource](https://mintsource.dev/contact?utm_source=github&utm_medium=readme&utm_campaign=ropenpyxl&utm_content=contact) |

MintSource's engineering standard — compiled Rust and Go backends, PostgreSQL
19, prepared statements, human review before publishing and direct support from
the authors — is the same standard applied to ropenpyxl. Explore the
[MintSource catalogue](https://mintsource.dev/categories/all?utm_source=github&utm_medium=readme&utm_campaign=ropenpyxl&utm_content=catalogue)
for more production-ready source code, or read about the
[CodeCanyon alternative and benchmark method](https://mintsource.dev/sell-code-codecanyon-alternative?utm_source=github&utm_medium=readme&utm_campaign=ropenpyxl&utm_content=benchmark).

---

## Project layout

```
src/                     Rust core (PyO3): reader, writer, style conversion, utils
python/ropenpyxl/        Python facade, stubs (py.typed, _core.pyi)
tests/                   700+ pytest tests + generated fixtures (tests/assets)
assets/                  sample CSV/XLSX, logo, manifest
benchmarks/              reproducible benchmark + latest results
docs/                    architecture, migration, API, performance, development, Vietnamese guide
overrides/               MkDocs Material SEO template (JSON-LD, keywords, author meta)
examples/                runnable examples
scripts/                 asset generation and release checks
.github/                 CI, release and docs workflows, issue templates
```

## License

MIT. See [LICENSE](https://github.com/coffeecms/ropenpyxl/blob/main/LICENSE). ropenpyxl builds on calamine (MIT) and
rust_xlsxwriter (MIT OR Apache-2.0); their licenses apply to those components.

---

**ropenpyxl** · ultra-fast Excel reader and writer for Python · built with Rust
by **[MintSource](https://mintsource.dev/?utm_source=github&utm_medium=readme&utm_campaign=ropenpyxl&utm_content=footer "MintSource — production-ready software, source included")**
· source at **[coffeecms/ropenpyxl](https://github.com/coffeecms/ropenpyxl)**.
