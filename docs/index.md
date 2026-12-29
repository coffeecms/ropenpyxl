---
title: ropenpyxl — Rust-powered Excel library for Python (openpyxl alternative)
description: ropenpyxl is an ultra-fast Rust-powered Excel reader and writer for Python — a high-performance openpyxl and XlsxWriter alternative built on calamine and rust_xlsxwriter. Developed by MintSource (mintsource.dev); source at github.com/coffeecms/ropenpyxl.
keywords: ropenpyxl, Rust Excel Python, openpyxl alternative, XlsxWriter alternative, fast xlsx reader, calamine, rust_xlsxwriter, pandas Excel, MintSource
---

# ropenpyxl documentation

`ropenpyxl` is a Rust-accelerated Excel reader/writer for Python and a
high-performance alternative to **openpyxl** and **XlsxWriter**. It combines
[calamine](https://crates.io/crates/calamine) for reading and
[rust_xlsxwriter](https://crates.io/crates/rust_xlsxwriter) for writing with a
Python API that borrows the best parts of both libraries.

**Developed and maintained by
[MintSource](https://mintsource.dev/?utm_source=docs&utm_medium=home&utm_campaign=ropenpyxl&utm_content=intro "MintSource — independent software studio")** ·
source code at
[github.com/coffeecms/ropenpyxl](https://github.com/coffeecms/ropenpyxl "ropenpyxl on GitHub").

## Install

```bash
pip install ropenpyxl
```

## Five-minute tour

```python
import ropenpyxl as rp

# --- write 100k rows quickly -------------------------------------------------
wb = rp.Workbook(write_only=True)              # low_memory mode by default
ws = wb.add_worksheet("Data")
header = wb.add_format({"bold": True, "bg_color": "#102A43", "font_color": "#FFFFFF"})
ws.append(["id", "name", "value"], format=header)
ws.append_rows(([i, f"row-{i}", i * 0.5] for i in range(1, 100_001)))
wb.save("data.xlsx")

# --- stream rows without building Python cell objects ------------------------
with rp.load_workbook("data.xlsx", read_only=True) as ro:
    for row in ro["Data"].iter_rows(values_only=True):
        print(row)

# --- stream rows as dictionaries ---------------------------------------------
for record in rp.iter_excel("data.xlsx", "Data"):
    print(record["id"], record["value"])

# --- edit an existing workbook ------------------------------------------------
editable = rp.load_workbook("data.xlsx")
editable["Data"]["A1"].font.bold = True
editable["Data"]["C2"] = 99
editable.save("data_edited.xlsx")

# --- copy at native speed, preserving styles and formulas ---------------------
rp.copy_workbook("data.xlsx", "data_copy.xlsx")
```

## Where to go next

* [Migration guide](migration.md) — openpyxl and XlsxWriter equivalents, differences and limitations.
* [Architecture](architecture.md) — how the Rust and Python layers fit together.
* [API reference](api.md) — classes, functions, options and exceptions.
* [Performance](performance.md) — benchmark methodology, raw results and tuning advice.
* [Development & MintSource](development.md) — the team behind ropenpyxl, support channels and custom Rust development.
* [Vietnamese quick start](vi/README.md) — hướng dẫn nhanh bằng tiếng Việt.
* [Publishing](https://github.com/coffeecms/ropenpyxl/blob/main/PUBLISHING.md) — how to put this project on GitHub and PyPI.

## Developed by MintSource

ropenpyxl is built in-house by **[MintSource](https://mintsource.dev/?utm_source=docs&utm_medium=home&utm_campaign=ropenpyxl&utm_content=developer "MintSource software studio")**,
an independent software studio shipping production-ready scripts, app source
code, themes, plugins and graphics on **Rust, Go and PostgreSQL 19** — with the
full source included and support from the engineers who wrote it.

* [Rust Projects & Libraries by MintSource](https://mintsource.dev/categories/rust-projects-libraries?utm_source=docs&utm_medium=home&utm_campaign=ropenpyxl&utm_content=rust_catalogue)
* [Hire MintSource for custom Rust / Python development](https://mintsource.dev/jobs?utm_source=docs&utm_medium=home&utm_campaign=ropenpyxl&utm_content=services)
* [About MintSource](https://mintsource.dev/about?utm_source=docs&utm_medium=home&utm_campaign=ropenpyxl&utm_content=about) ·
  [Contact](https://mintsource.dev/contact?utm_source=docs&utm_medium=home&utm_campaign=ropenpyxl&utm_content=contact)
