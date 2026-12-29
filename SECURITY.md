# Security policy

## Supported versions

ropenpyxl is maintained by MintSource at
[github.com/coffeecms/ropenpyxl](https://github.com/coffeecms/ropenpyxl).

| Version | Supported |
|---|---|
| 1.x | yes |
| < 1.0 | no |

## Reporting a vulnerability

Please **do not** open a public GitHub issue for security problems.

Use GitHub's private vulnerability reporting on
[coffeecms/ropenpyxl](https://github.com/coffeecms/ropenpyxl/security/advisories/new)
(**Security → Report a vulnerability**) or contact the MintSource team through
[mintsource.dev/contact](https://mintsource.dev/contact?utm_source=github&utm_medium=security&utm_campaign=ropenpyxl&utm_content=report).
ropenpyxl is developed and maintained by
[MintSource](https://mintsource.dev/?utm_source=github&utm_medium=security&utm_campaign=ropenpyxl&utm_content=intro).
Include:

- a description of the issue and its impact,
- the ropenpyxl version, Python version, OS and architecture,
- a minimal reproducer file or byte sequence if possible (zip + workbook),
- any suggested fix or mitigation.

We aim to acknowledge reports within 3 business days, provide an initial
assessment within 7 days and coordinate disclosure after a fix is released.
Please allow us a reasonable window before publishing details.

## Scope

ropenpyxl parses untrusted spreadsheet files with calamine and writes files
with rust_xlsxwriter. Areas of interest include:

- memory exhaustion / denial of service from crafted workbooks (for example
  huge dense ranges, zip bombs, excessive shared strings),
- zip-slip or path traversal while reading containers,
- XML external entity (XXE) or entity-expansion issues,
- panics or unwinds crossing the Python FFI boundary,
- package/extraction path issues in build or release tooling.

The core Rust code contains no `unsafe` blocks. The library does not execute
formulas, macros or external links, and does not extract archive entries to
disk.

## Known design limits (not vulnerabilities)

- Calamine's 100M-cell dense-range guard intentionally raises `ValueError` for
  extremely sparse bounding boxes; this is a safe failure, not a bug.
- Excel formulas are stored verbatim. A malicious formula in a workbook is
  simply text in the output file until a spreadsheet application opens it.
- `preserve_vba=True` copies the source file byte-for-byte; ropenpyxl never
  inspects or executes VBA.
- The CLI reads/writes only paths explicitly supplied by the caller.

## Dependency hygiene

CI installs locked Rust dependencies (`Cargo.lock` is committed), runs the
Rust test/lint gates and the Python suite on every push. `cargo audit`/Dependabot
can be enabled in GitHub settings; updates to calamine, rust_xlsxwriter and
PyO3 should be reviewed against their security advisories before merging.

## Hardening tips for applications

- Validate file size/type before accepting uploads and enforce per-request
  time/size limits.
- Treat `Writer` output paths as trusted input; do not construct them directly
  from user-supplied filenames without sanitisation.
- Do not use `data_only=True` values as trusted calculations; cached formula
  results can be stale or forged by whoever created the file.
- When exporting untrusted text to CSV, remember spreadsheet applications may
  interpret cells starting with `=`, `+`, `-` or `@`; sanitise at the boundary
  if the CSV is opened by end users.
