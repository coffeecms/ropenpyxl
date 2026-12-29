# Contributing to ropenpyxl

Thanks for helping improve ropenpyxl! This guide covers the development
workflow, coding standards and test expectations.

ropenpyxl is developed and maintained by
[MintSource](https://mintsource.dev/?utm_source=github&utm_medium=contributing&utm_campaign=ropenpyxl&utm_content=intro),
an independent software studio. The canonical repository is
[coffeecms/ropenpyxl](https://github.com/coffeecms/ropenpyxl).

## Development setup

Requirements: Rust 1.89+, Python 3.9+, a C compiler for your platform, and
`maturin` (installed through pip).

```bash
git clone https://github.com/coffeecms/ropenpyxl.git
cd ropenpyxl
python -m venv .venv
# Windows: .venv\Scripts\activate    POSIX: source .venv/bin/activate
python -m pip install --upgrade pip
python -m pip install "maturin>=1.8,<2" pytest pytest-cov hypothesis openpyxl XlsxWriter psutil Pillow pandas PyYAML
python -m pip install -e . --no-build-isolation
python -m pytest -q
```

For a faster Rust edit/compile loop inside an activated virtual environment:

```bash
maturin develop --release
```

## Repository layout

| Path | Purpose |
|---|---|
| `src/` | Rust core: `reader.rs`, `writer.rs`, `style.rs`, `utils.rs`, `lib.rs` |
| `python/ropenpyxl/` | Python facade, type stubs (`py.typed`, `_core.pyi`) |
| `tests/` | pytest suite and generated fixtures (`tests/assets`) |
| `benchmarks/` | benchmark script and published results |
| `scripts/` | `generate_assets.py`, `check_release.py` |
| `docs/` | MkDocs documentation including Vietnamese quick start |
| `assets/` | sample data, logo, manifest |

## Coding standards

### Rust

- Run `cargo fmt` and `cargo clippy --all-targets -- -D warnings`; CI denies
  warnings.
- No `unsafe` in the crate. No `unwrap()`/`expect()` on fallible input paths.
- Public error paths return `PyResult` with built-in Python exception types
  that carry actionable messages (`ValueError`, `TypeError`, `KeyError`,
  `OSError`, `RuntimeError`).
- Keep FFI hot paths lean: borrow Python strings instead of copying, intern
  formats once, avoid per-row Python object churn.
- Document public Rust items with `///` and add focused unit tests for pure
  helpers.
- Bump the MSRV deliberately: `rust-version` in `Cargo.toml` (currently 1.89,
  required by calamine 0.41).

### Python

- Python 3.9+ syntax; use `from __future__ import annotations`.
- Public modules are fully type annotated; keep `_core.pyi` in sync with Rust
  signatures.
- Follow PEP 8, keep imports grouped, prefer explicit exception types.
- User-facing docs and errors should be clear and example-driven.

## Tests

- Every bug fix needs a regression test; every feature needs positive, error
  and edge-case coverage.
- Put tests in the numbered file matching the area you touch.
- Use `tmp_path` for outputs and never modify committed fixtures; use the
  `asset_copy` fixture when a test needs to edit a fixture.
- Performance tests must keep generous thresholds so CI remains reliable;
  publish real measurements through `benchmarks/benchmark.py` instead.
- Property-based tests live in `test_14_property_based.py`; keep generators
  deterministic and avoid excessive example counts.

Run the complete local gate before opening a pull request:

```bash
cargo fmt --check
cargo clippy --all-targets -- -D warnings
cargo test
python -m pytest -q
python scripts/check_release.py
```

## Adding or changing an API

1. Open an issue or draft PR describing the use case and proposed signature.
2. Update Rust bindings (if any), Python facade, `_core.pyi`, docs (`docs/api.md`)
   and tests together.
3. Update `CHANGELOG.md` under `[Unreleased]`.
4. Keep backwards compatibility in mind: prefer new keywords/methods over
   changing existing positional behaviour. Breaking changes need a major bump.

## Regenerating fixtures and assets

```bash
python scripts/generate_assets.py
```

This deterministically rebuilds `tests/assets/*` and `assets/*` (sample sales
workbook/CSV, logo, ODS fixture, large 5,000-row fixture). Commit the regenerated
files together with the script change that requires them.

## Performance changes

- Never trade correctness for speed without tests proving equivalence.
- Quote before/after numbers from `python benchmarks/benchmark.py` (include the
  machine/version context) in the pull request.
- Keep memory flat in streaming modes; run
  `pytest tests/test_12_performance_and_concurrency.py -q` and monitor RSS.

## Commit and pull request style

- Use clear, imperative commit subjects (for example
  `Add cached-result support to import_sheet`).
- Keep pulls focused; describe the problem, approach, tests run and any
  user-visible trade-offs.
- Update docs when behaviour or public API changes.

## Reporting security issues

Please do not open public issues for vulnerabilities. Follow
[`SECURITY.md`](SECURITY.md).

By contributing you agree that your contributions are licensed under the MIT
License and that you will follow the [Code of Conduct](CODE_OF_CONDUCT.md).
