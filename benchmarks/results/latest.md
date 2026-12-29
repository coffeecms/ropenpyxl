# ropenpyxl benchmark results

Generated: `2026-12-29T05:25:38+00:00`

- Dataset: **100,000 rows x 10 columns** (1,000,000 cells)
- ropenpyxl: `1.0.0`
- python: `3.11.2`
- openpyxl: `3.1.5`
- XlsxWriter: `3.2.9`
- platform: `Windows-10-10.0.26200-SP0`

Times are wall-clock seconds for the complete operation (including workbook save/load).
`Speedup` compares each engine against the corresponding ropenpyxl streaming mode.

## Write

| Engine | Mode | Time (s) | Cells/s | Speedup vs ropenpyxl | RSS before -> after (MB) |
|---|---|---:|---:|---:|---:|
| ropenpyxl | write_only low_memory | 0.706 | 1,416,431 | 1.00x | 68 -> 68 |
| ropenpyxl | write_only standard | 0.747 | 1,339,226 | 1.00x | 68 -> 69 |
| openpyxl | write_only | 6.213 | 160,950 | 8.80x | 73 -> 92 |
| XlsxWriter | constant_memory | 6.926 | 144,388 | 9.81x | 69 -> 73 |
| openpyxl | default (in-memory) | 7.314 | 136,718 | 10.36x | 92 -> 300 |

## Read

| Engine | Mode | Time (s) | Cells/s | Speedup vs ropenpyxl | RSS before -> after (MB) |
|---|---|---:|---:|---:|---:|
| ropenpyxl | read_only values_only | 1.198 | 834,516 | 1.00x | 98 -> 96 |
| ropenpyxl | read_only formulas | 1.218 | 820,883 | 1.00x | 96 -> 97 |
| openpyxl | read_only | 5.668 | 176,442 | 4.73x | 96 -> 114 |
| openpyxl | default (in-memory) | 8.807 | 113,545 | 7.35x | 98 -> 479 |

## File sizes

| Writer | Size (bytes) |
|---|---:|
| ropenpyxl_low_memory | 6,021,336 |
| ropenpyxl_standard | 6,124,813 |
| xlsxwriter | 5,995,856 |

## Notes

- The read benchmark uses the same ropenpyxl-generated workbook for every reader.
- RSS is resident set size sampled before and after each timed block and is indicative only;
  Python's allocator and the operating system may retain freed memory between runs.
- Results depend on CPU, storage, Python build and library versions; run `python benchmarks/benchmark.py`
  on your own hardware before making purchasing or migration decisions.

