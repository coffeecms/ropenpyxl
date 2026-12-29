---
title: Performance — ropenpyxl vs openpyxl and XlsxWriter benchmark
description: Reproducible 1,000,000-cell benchmark of ropenpyxl (Rust Excel library for Python) against openpyxl and XlsxWriter — 8.8x–10.4x faster streaming writes, 4.7x–7.4x faster reads and flat memory. Developed by MintSource.
keywords: ropenpyxl benchmark, openpyxl benchmark, XlsxWriter benchmark, fast Excel Python, Rust Excel speed, streaming xlsx, MintSource
---

# Performance

ropenpyxl is developed by
[MintSource](https://mintsource.dev/?utm_source=docs&utm_medium=performance&utm_campaign=ropenpyxl&utm_content=intro "MintSource software studio") ·
source at [github.com/coffeecms/ropenpyxl](https://github.com/coffeecms/ropenpyxl).

## Published benchmark (100,000 rows × 10 columns = 1,000,000 cells)

Environment: Windows 11 (10.0.26200), CPython 3.11.2, ropenpyxl 1.0.0,
openpyxl 3.1.5, XlsxWriter 3.2.9. Raw report:
[`benchmarks/results/latest.md`](https://github.com/coffeecms/ropenpyxl/blob/main/benchmarks/results/latest.md).

| Group | Engine | Mode | Time (s) | Cells/s | Speed-up vs ropenpyxl | RSS before → after (MB) |
|---|---|---|---:|---:|---:|---:|
| write | **ropenpyxl** | write_only low_memory | **0.706** | 1,416,431 | 1.00× | 68 → 68 |
| write | ropenpyxl | write_only standard | 0.747 | 1,339,226 | 1.00× | 68 → 69 |
| write | openpyxl | write_only | 6.213 | 160,950 | 8.80× | 73 → 92 |
| write | XlsxWriter | constant_memory | 6.926 | 144,388 | 9.81× | 69 → 73 |
| write | openpyxl | default (in-memory) | 7.314 | 136,718 | 10.36× | 92 → 300 |
| read | **ropenpyxl** | read_only values_only | **1.198** | 834,516 | 1.00× | 98 → 96 |
| read | ropenpyxl | read_only formulas | 1.218 | 820,883 | 1.00× | 96 → 97 |
| read | openpyxl | read_only | 5.668 | 176,442 | 4.73× | 96 → 114 |
| read | openpyxl | default (in-memory) | 8.807 | 113,545 | 7.35× | 98 → 479 |

File sizes: ropenpyxl low_memory 6,021,336 bytes; ropenpyxl standard 6,124,813
bytes; XlsxWriter 5,995,856 bytes.

### What the numbers mean

* Streaming **writes** are **8.8× faster than openpyxl write_only**, **9.8× faster
  than XlsxWriter constant_memory**, and **10.4× faster than openpyxl's default
  in-memory writer**, at roughly 1.4 million cells/s including zip compression.
* Streaming **reads** are **4.7× faster than openpyxl read_only**, **7.4× faster
  than openpyxl's default loader**, at ~0.83 million cells/s including building
  Python tuples.
* Memory is the biggest practical difference: openpyxl's default read and write
  paths grew RSS by roughly **380 MB** and **208 MB** for this dataset, while
  ropenpyxl's streaming modes stayed essentially flat.
* The original product brief hoped for a 20–50× end-to-end speed-up. We do not
  claim that: our measured end-to-end range on this workload is **4.7×–10.4×**.
  Both baselines already rely on compiled XML/zip work, so a 20–50× margin over
  them is not realistic without changing semantics. On workloads dominated by
  Python object churn (wide styling, heavy dates, very sparse irregular sheets),
  the gap can be larger; run the benchmark on your own data.

## Reproducing

```bash
python benchmarks/benchmark.py               # 100k rows x 10 cols, writes latest.md/json
python benchmarks/benchmark.py --quick       # 10k rows for a fast check
python benchmarks/benchmark.py --skip-slow   # skip openpyxl default in-memory baselines
```

The benchmark writes every file to disk and reads from the same
ropenpyxl-generated workbook for all readers. Each timed block includes workbook
creation, data writing and `save`/`close`, or `load_workbook` plus iteration over
every cell.

## Tuning checklist

### Reading

1. Use `load_workbook(path, read_only=True)` — it avoids Python cell objects.
2. Iterate with `iter_rows(values_only=True)` or `.values`; avoid `ws.cell(r, c)`
   inside loops (each call crosses the FFI and constructs a `ReadOnlyCell`).
3. Use `data_only=True` when you only need cached results; formula mode adds a
   formula range lookup per cell.
4. Iterate the sheet once, top to bottom. `iter_cols` is inherently less cache
   friendly and gathers values column-by-column in Python.
5. Close the workbook (or use `with`) to release file handles and the Rust cache.
6. Use `iter_excel` / `read_records` for dictionary records; they stream rows
   without loading a whole sheet into Python objects.

### Writing

1. Use `Workbook(write_only=True)` (default `low_memory`) and `append_rows(...)`
   or `write_rows(...)` so an entire block is passed to Rust in one call.
2. Prefer generators over pre-built lists when data is produced incrementally;
   rows are consumed streaming and not stored in Python.
3. Call `set_column`, `set_row`, `freeze_panes`, `autofilter` **before** writing
   data in low-memory modes.
4. Reuse `Format` objects; each unique style is converted and interned once.
   Many unique styles increase file size and style-table work in every engine.
5. Use `constant_memory` for the smallest RSS and `low_memory` when repeated
   strings matter for file size. `standard` is best for random-access edits and
   cells written out of row order.
6. For 100% CPU-bound zip creation, saving releases the GIL inside Rust
   (`py.detach`), so multiple threads saving independent workbooks can overlap.

### Editing loaded workbooks

* Editable mode is designed for moderate edit volumes on top of a mostly
  unchanged workbook. The untouched bulk is imported natively; only dirty cells
  are overlaid.
* For very large transformations, stream-read with `read_only=True` and
  stream-write a new workbook with `write_only=True` instead of editing in place.
* Use `copy_workbook` when the goal is a faithful structured copy without edits.

## Streaming memory

In `test_12_performance_and_concurrency.py`:

* A 5,001 × 8 sheet is streamed into Python row tuples with a Python heap peak
  below 8 MB (Tracemalloc) because only one row is materialised at a time.
* Writing 25,000 × 7 rows in `low_memory` mode grows process RSS by well under
  120 MB on the test machine (typical observed growth is single-digit MB) even
  though the uncompressed cell payload is many megabytes.
* 20,000 rows in `constant_memory` mode and 30 repeated open/edit/close cycles
  pass in the same suite.

## Notes on fairness

* The benchmark uses native write-only/streaming paths for every engine and
  writes the same data values and formats (no per-cell styles in the timed
  writes, to isolate raw throughput).
* ropenpyxl's editable `Workbook` with per-cell Python objects is slower than
  the streaming write path by design; it targets compatibility, not peak
  throughput. Use the streaming APIs for hot paths.
* Timings vary with CPU, disk, antivirus, Python build and zip library version.
  Run the script on the target machine before making decisions.
